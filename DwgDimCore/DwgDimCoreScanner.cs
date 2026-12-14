using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Runtime;

[assembly: CommandClass(typeof(DwgDimCore.DwgDimCoreScanner))]

namespace DwgDimCore
{
    /// <summary>
    /// 专供 accoreconsole.exe 无界面宿主使用的极简零依赖 DWG 外形尺寸与进深提取程序集
    /// 仅引用 accoremgd.dll + acdbmgd.dll，不与任何已安装的 CAD UI 插件产生命令名冲突 (eDuplicateKey)
    /// </summary>
    public class DwgDimCoreScanner
    {
        private static readonly Regex DepthRegex = new Regex(
            @"(?:高度|高|深度|深|厚度|[HDhd])\s*[:：=]?\s*(\d+(?:\.\d+)?)\s*(?:mm)?",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        [CommandMethod("XR_ACCORE_SCAN_DWG_DIM")]
        public static void ScanDwgDimensionsCommand()
        {
            string taskFile = Environment.GetEnvironmentVariable("XR_DWG_SCAN_TASK_FILE")
                              ?? Path.Combine(Path.GetTempPath(), "xr_dwg_scan_tasks.txt");
            string outFile = Environment.GetEnvironmentVariable("XR_DWG_SCAN_OUT_FILE")
                             ?? Path.Combine(Path.GetTempPath(), "xr_dwg_scan_out.tsv");

            if (string.IsNullOrWhiteSpace(taskFile) || !File.Exists(taskFile)) return;

            var outputLines = new List<string>();
            try
            {
                string[] lines = File.ReadAllLines(taskFile, Encoding.UTF8);
                foreach (string rawLine in lines)
                {
                    string path = (rawLine ?? string.Empty).Trim();
                    if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) continue;

                    try
                    {
                        using (var db = new Database(false, true))
                        {
                            db.ReadDwgFile(path, FileOpenMode.OpenForReadAndAllShare, false, null);
                            string? tsvLine = ExtractToTsvLine(db, path);
                            if (!string.IsNullOrEmpty(tsvLine))
                            {
                                outputLines.Add(tsvLine!);
                            }
                        }
                    }
                    catch
                    {
                        // 单张图纸读取异常不阻断其余图纸
                    }
                }

                File.WriteAllLines(outFile, outputLines, new UTF8Encoding(false));
            }
            catch
            {
            }
        }

        private static string? ExtractToTsvLine(Database db, string filePath)
        {
            var fi = new FileInfo(filePath);
            double minX = double.MaxValue, minY = double.MaxValue;
            double maxX = double.MinValue, maxY = double.MinValue;
            bool hasValidEntity = false;

            double extractedDepth = 0.0;
            bool hasTextDepth = false;
            string? matchedText = null;

            using (Transaction tr = db.TransactionManager.StartTransaction())
            {
                BlockTable bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                BlockTableRecord btr = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForRead);

                foreach (ObjectId id in btr)
                {
                    try
                    {
                        Entity? ent = tr.GetObject(id, OpenMode.ForRead) as Entity;
                        if (ent == null || !ent.Visible) continue;

                        try
                        {
                            Extents3d ext = ent.GeometricExtents;
                            minX = Math.Min(minX, ext.MinPoint.X);
                            minY = Math.Min(minY, ext.MinPoint.Y);
                            maxX = Math.Max(maxX, ext.MaxPoint.X);
                            maxY = Math.Max(maxY, ext.MaxPoint.Y);
                            hasValidEntity = true;
                        }
                        catch
                        {
                        }

                        if (ent is DBText dbText)
                        {
                            CheckAndParseTextForDepth(dbText.TextString, ref extractedDepth, ref hasTextDepth, ref matchedText);
                        }
                        else if (ent is MText mText)
                        {
                            CheckAndParseTextForDepth(mText.Text, ref extractedDepth, ref hasTextDepth, ref matchedText);
                        }
                        else if (ent is BlockReference br && br.AttributeCollection != null && br.AttributeCollection.Count > 0)
                        {
                            foreach (ObjectId attId in br.AttributeCollection)
                            {
                                try
                                {
                                    AttributeReference? attRef = tr.GetObject(attId, OpenMode.ForRead) as AttributeReference;
                                    if (attRef != null && !string.IsNullOrWhiteSpace(attRef.TextString))
                                    {
                                        CheckAndParseTextForDepth(attRef.TextString, ref extractedDepth, ref hasTextDepth, ref matchedText);
                                    }
                                }
                                catch { }
                            }
                        }
                    }
                    catch
                    {
                    }
                }

                tr.Commit();
            }

            double width = 0.0;
            double height = 0.0;
            if (hasValidEntity && maxX > minX && maxY > minY)
            {
                width = Math.Round(maxX - minX, 1);
                height = Math.Round(maxY - minY, 1);
            }

            if (!hasValidEntity && !hasTextDepth) return null;

            if (!hasTextDepth || extractedDepth <= 0)
            {
                extractedDepth = 65.0;
            }

            string cleanMatched = (matchedText ?? string.Empty).Replace("\t", " ").Replace("\r", " ").Replace("\n", " ");
            return string.Join("\t", new[]
            {
                filePath,
                width.ToString("F1", CultureInfo.InvariantCulture),
                height.ToString("F1", CultureInfo.InvariantCulture),
                Math.Round(extractedDepth, 1).ToString("F1", CultureInfo.InvariantCulture),
                hasTextDepth ? "1" : "0",
                cleanMatched,
                fi.LastWriteTimeUtc.Ticks.ToString(CultureInfo.InvariantCulture),
                fi.Length.ToString(CultureInfo.InvariantCulture)
            });
        }

        private static void CheckAndParseTextForDepth(string text, ref double extractedDepth, ref bool hasTextDepth, ref string? matchedText)
        {
            if (string.IsNullOrWhiteSpace(text)) return;

            if (!text.Contains("高") && !text.Contains("深") && !text.Contains("厚") &&
                !text.Contains("H") && !text.Contains("h") && !text.Contains("D") && !text.Contains("d"))
            {
                return;
            }

            Match match = DepthRegex.Match(text);
            if (match.Success && match.Groups.Count > 1)
            {
                if (double.TryParse(match.Groups[1].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double val))
                {
                    if (val >= 15.0 && val <= 1200.0 && val > extractedDepth)
                    {
                        extractedDepth = val;
                        hasTextDepth = true;
                        matchedText = match.Value.Trim();
                    }
                }
            }
        }
    }
}
