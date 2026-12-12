using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text;

namespace AntigravityOfficeCom
{
    internal static class OfficeAutomationEngine
    {
        private sealed class ExcelSnapshotItem
        {
            public string SheetName;
            public string RangeAddress;
            public object FormulaMatrix;
        }

        private static string lastWordSnapshotXml;
        private static string lastWordSnapshotText;
        private static List<ExcelSnapshotItem> lastExcelSnapshot = new List<ExcelSnapshotItem>();
        private static List<List<string>> lastPptSnapshot = new List<List<string>>();

        public static string GetSelectionSignature(object applicationObj, string hostApp)
        {
            if (applicationObj == null)
            {
                return null;
            }
            try
            {
                dynamic app = applicationObj;
                if (hostApp == "excel")
                {
                    dynamic wb = app.ActiveWorkbook;
                    dynamic sel = app.Selection;
                    if (wb == null || sel == null) return null;
                    string sheetName = "";
                    try { sheetName = (string)sel.Worksheet.Name; } catch { }
                    string addr = "";
                    try { addr = (string)sel.Address[false, false]; } catch { try { addr = (string)sel.Address; } catch { } }
                    return (string)wb.Name + "|" + sheetName + "|" + addr;
                }
                if (hostApp == "powerpoint")
                {
                    dynamic pres = app.ActivePresentation;
                    if (pres == null) return null;
                    int count = (int)pres.Slides.Count;
                    int activeIdx = 0;
                    try { activeIdx = (int)app.ActiveWindow.View.Slide.SlideIndex; } catch { }
                    return (string)pres.Name + "|" + count + "|" + activeIdx;
                }
                dynamic doc = app.ActiveDocument;
                if (doc == null) return null;
                int s = 0;
                int e = 0;
                try
                {
                    dynamic sel = app.Selection;
                    s = (int)sel.Start;
                    e = (int)sel.End;
                }
                catch
                {
                }
                return (string)doc.Name + "|" + s + ":" + e;
            }
            catch
            {
                return null;
            }
        }

        public static object Execute(
            object applicationObj,
            string hostApp,
            string method,
            Dictionary<string, object> p)
        {
            if (applicationObj == null)
            {
                throw new InvalidOperationException("Microsoft Office application reference is not ready.");
            }
            if (p == null)
            {
                p = new Dictionary<string, object>();
            }

            if (method == "office.getDocumentTitle")
            {
                return GetDocumentTitle(applicationObj, hostApp);
            }
            if (method == "office.getSelectionLabel")
            {
                return GetSelectionLabel(applicationObj, hostApp);
            }
            if (method == "office.readContext")
            {
                string scope = GetString(p, "scope", "");
                return ReadContext(applicationObj, hostApp, scope);
            }
            if (method == "office.captureSnapshot")
            {
                object argsObj = p.ContainsKey("args") ? p["args"] : null;
                return CaptureSnapshot(applicationObj, hostApp, argsObj);
            }
            if (method == "office.rollback")
            {
                return Rollback(applicationObj, hostApp);
            }
            if (method == "office.applyProposal")
            {
                Dictionary<string, object> proposal = GetDict(p, "proposal");
                if (proposal == null)
                {
                    throw new ArgumentException("Missing proposal payload.");
                }
                string modeOverride = GetString(p, "modeOverride", "");
                ApplyProposal(applicationObj, hostApp, proposal, modeOverride);
                Dictionary<string, object> res = new Dictionary<string, object>();
                res["applied"] = true;
                return res;
            }

            throw new NotSupportedException("Unsupported COM host method: " + method);
        }

        private static Dictionary<string, object> GetDocumentTitle(object applicationObj, string hostApp)
        {
            Dictionary<string, object> res = new Dictionary<string, object>();
            res["hostApp"] = hostApp;
            string title = null;
            try
            {
                dynamic app = applicationObj;
                if (hostApp == "excel")
                {
                    dynamic wb = app.ActiveWorkbook;
                    if (wb != null) title = (string)wb.Name;
                }
                else if (hostApp == "powerpoint")
                {
                    dynamic pres = app.ActivePresentation;
                    if (pres != null) title = (string)pres.Name;
                }
                else
                {
                    dynamic doc = app.ActiveDocument;
                    if (doc != null) title = (string)doc.Name;
                }
            }
            catch
            {
            }
            res["title"] = title;
            return res;
        }

        private static Dictionary<string, object> GetSelectionLabel(object applicationObj, string hostApp)
        {
            Dictionary<string, object> res = new Dictionary<string, object>();
            res["hostApp"] = hostApp;
            try
            {
                dynamic app = applicationObj;
                if (hostApp == "excel")
                {
                    dynamic sel = app.Selection;
                    if (sel != null)
                    {
                        string addr = "";
                        try { addr = (string)sel.Address[false, false]; } catch { addr = (string)sel.Address; }
                        res["address"] = addr;
                    }
                }
                else if (hostApp == "powerpoint")
                {
                    dynamic pres = app.ActivePresentation;
                    if (pres != null)
                    {
                        res["slideCount"] = (int)pres.Slides.Count;
                    }
                }
                else
                {
                    dynamic sel = app.Selection;
                    if (sel != null)
                    {
                        string text = ((string)(sel.Text ?? "")).Trim();
                        if (!string.IsNullOrEmpty(text))
                        {
                            string[] words = text.Split(new char[] { ' ', '\t', '\r', '\n', '\a' }, StringSplitOptions.RemoveEmptyEntries);
                            res["wordCount"] = words.Length;
                        }
                    }
                }
            }
            catch
            {
            }
            return res;
        }

        private static Dictionary<string, object> ReadContext(object applicationObj, string hostApp, string scope)
        {
            if (hostApp == "excel")
            {
                return ReadExcelContext(applicationObj);
            }
            if (hostApp == "powerpoint")
            {
                return ReadPowerPointContext(applicationObj, scope);
            }
            return ReadWordContext(applicationObj);
        }

        private static Dictionary<string, object> ReadWordContext(object applicationObj)
        {
            dynamic app = applicationObj;
            dynamic doc = app.ActiveDocument;
            if (doc == null)
            {
                throw new InvalidOperationException("No active Word document is open.");
            }

            string selectedText = "";
            try { selectedText = CleanWordText((string)(app.Selection.Text ?? "")).Trim(); } catch { }

            StringBuilder outlineSb = new StringBuilder();
            int paraCount = 0;
            try
            {
                dynamic paras = doc.Paragraphs;
                paraCount = (int)paras.Count;
                int limit = Math.Min(paraCount, 400);
                for (int i = 1; i <= limit; i++)
                {
                    dynamic para = paras[i];
                    string styleName = "";
                    try { styleName = (string)para.get_Style().NameLocal; } catch { }
                    if (styleName.IndexOf("Heading", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        string pText = CleanWordText((string)(para.Range.Text ?? "")).Trim();
                        if (!string.IsNullOrEmpty(pText))
                        {
                            outlineSb.AppendLine("[" + styleName + "] " + pText);
                        }
                    }
                }
            }
            catch
            {
            }

            string bodyText = "";
            try { bodyText = CleanWordText((string)(doc.Content.Text ?? "")); } catch { }

            List<string> sections = new List<string>();
            if (!string.IsNullOrEmpty(selectedText))
            {
                sections.Add("=== SELEKSI AKTIF ===\n" + selectedText);
            }
            string outline = outlineSb.ToString().Trim();
            if (!string.IsNullOrEmpty(outline))
            {
                sections.Add("=== OUTLINE ===\n" + outline);
            }
            sections.Add("=== ISI DOKUMEN ===\n" + bodyText);

            string combined = string.Join("\n\n", sections.ToArray());
            Dictionary<string, object> snap = new Dictionary<string, object>();
            snap["hostApp"] = "word";
            snap["scope"] = "full_document";
            snap["addressOrSectionRef"] = string.Format("Seluruh Dokumen ({0} paragraf)", paraCount);
            snap["content"] = combined;
            snap["tokenEstimate"] = EstimateTokens(combined);
            return snap;
        }

        private static Dictionary<string, object> ReadExcelContext(object applicationObj)
        {
            dynamic app = applicationObj;
            dynamic wb = app.ActiveWorkbook;
            if (wb == null)
            {
                throw new InvalidOperationException("No active Excel workbook is open.");
            }

            List<string> sections = new List<string>();
            bool anyTruncated = false;

            string selRef = "A1";
            try
            {
                dynamic sel = app.Selection;
                string sheetName = (string)sel.Worksheet.Name;
                string addr = (string)sel.Address[false, false];
                selRef = addr.Contains("!") ? addr : sheetName + "!" + addr;

                List<string> selLines;
                bool selTrunc;
                FormatExcelRange(sel, 50, 25, out selLines, out selTrunc);
                sections.Add(
                    "=== SELEKSI AKTIF (" + selRef + ") ===\n" +
                    (selLines.Count > 0 ? string.Join("\n", selLines.ToArray()) : "(sel terpilih saat ini kosong)"));
            }
            catch
            {
                sections.Add("=== SELEKSI AKTIF ===\n(sel terpilih tidak tersedia)");
            }

            dynamic sheets = wb.Worksheets;
            int sheetCount = (int)sheets.Count;
            for (int s = 1; s <= sheetCount; s++)
            {
                dynamic ws = sheets[s];
                string wsName = (string)ws.Name;
                dynamic used = ws.UsedRange;
                bool isEmptySheet = false;
                try
                {
                    if ((int)used.Rows.Count == 1 && (int)used.Columns.Count == 1)
                    {
                        object v = used.Value2;
                        object f = used.Formula;
                        if ((v == null || v.ToString() == "") && (f == null || f.ToString() == ""))
                        {
                            isEmptySheet = true;
                        }
                    }
                }
                catch
                {
                }

                if (isEmptySheet)
                {
                    sections.Add("=== SHEET: " + wsName + " ===\n(sheet kosong)");
                    continue;
                }

                string usedAddr = "A1";
                try { usedAddr = (string)used.Address[false, false]; } catch { }
                int rowCount = (int)used.Rows.Count;
                int colCount = (int)used.Columns.Count;
                List<string> lines;
                bool trunc;
                FormatExcelRange(used, 250, 50, out lines, out trunc);
                if (trunc) anyTruncated = true;

                sections.Add(
                    string.Format("=== SHEET: {0} (Used: {1}, {2}x{3}) ===\n", wsName, usedAddr, rowCount, colCount) +
                    (lines.Count > 0 ? string.Join("\n", lines.ToArray()) : "(tidak ada sel terisi)"));
            }

            string content = string.Join("\n\n", sections.ToArray());
            Dictionary<string, object> snap = new Dictionary<string, object>();
            snap["hostApp"] = "excel";
            snap["scope"] = "workbook";
            snap["addressOrSectionRef"] = string.Format("{0} | Workbook ({1} sheet)", selRef, sheetCount);
            snap["content"] = content;
            snap["truncated"] = anyTruncated;
            snap["tokenEstimate"] = EstimateTokens(content);
            return snap;
        }

        private static Dictionary<string, object> ReadPowerPointContext(object applicationObj, string scope)
        {
            dynamic app = applicationObj;
            dynamic pres = app.ActivePresentation;
            if (pres == null)
            {
                throw new InvalidOperationException("No active PowerPoint presentation is open.");
            }

            dynamic slides = pres.Slides;
            int slideCount = (int)slides.Count;
            List<Dictionary<string, object>> slideInfos = new List<Dictionary<string, object>>();

            for (int i = 1; i <= slideCount; i++)
            {
                dynamic slide = slides[i];
                List<string> texts = new List<string>();
                try
                {
                    dynamic shapes = slide.Shapes;
                    int shapeCount = (int)shapes.Count;
                    for (int j = 1; j <= shapeCount; j++)
                    {
                        dynamic shape = shapes[j];
                        try
                        {
                            if ((int)shape.HasTextFrame == -1 && (int)shape.TextFrame.HasText == -1)
                            {
                                string txt = (string)(shape.TextFrame.TextRange.Text ?? "");
                                if (!string.IsNullOrEmpty(txt))
                                {
                                    texts.Add(txt.Replace("\r", "\n"));
                                }
                            }
                        }
                        catch
                        {
                        }
                    }
                }
                catch
                {
                }

                Dictionary<string, object> info = new Dictionary<string, object>();
                info["index"] = i;
                try { info["id"] = slide.SlideID.ToString(); } catch { info["id"] = i.ToString(); }
                info["texts"] = texts;
                slideInfos.Add(info);
            }

            Dictionary<string, object> body = new Dictionary<string, object>();
            body["scope"] = string.IsNullOrEmpty(scope) ? "deck" : scope;
            body["slideCount"] = slideInfos.Count;
            body["slides"] = slideInfos;

            System.Web.Script.Serialization.JavaScriptSerializer ser =
                new System.Web.Script.Serialization.JavaScriptSerializer();
            string content = ser.Serialize(body);

            Dictionary<string, object> snap = new Dictionary<string, object>();
            snap["hostApp"] = "powerpoint";
            snap["scope"] = scope == "selection" ? "selection" : "deck";
            snap["addressOrSectionRef"] = string.Format("Presentasi ({0} slide)", slideInfos.Count);
            snap["content"] = content;
            snap["tokenEstimate"] = EstimateTokens(content);
            return snap;
        }

        private static object CaptureSnapshot(object applicationObj, string hostApp, object argsObj)
        {
            dynamic app = applicationObj;
            if (hostApp == "word")
            {
                dynamic doc = app.ActiveDocument;
                if (doc == null) return null;
                try { lastWordSnapshotXml = (string)doc.Content.WordOpenXML; } catch { lastWordSnapshotXml = null; }
                try { lastWordSnapshotText = (string)doc.Content.Text; } catch { lastWordSnapshotText = ""; }
                return lastWordSnapshotXml ?? lastWordSnapshotText;
            }

            if (hostApp == "excel")
            {
                lastExcelSnapshot = new List<ExcelSnapshotItem>();
                dynamic wb = app.ActiveWorkbook;
                if (wb == null) return false;

                ArrayList writes = argsObj as ArrayList;
                if (writes == null || writes.Count == 0)
                {
                    dynamic sel = app.Selection;
                    ExcelSnapshotItem item = new ExcelSnapshotItem();
                    item.SheetName = (string)sel.Worksheet.Name;
                    item.RangeAddress = (string)sel.Address[false, false];
                    item.FormulaMatrix = sel.Formula;
                    lastExcelSnapshot.Add(item);
                }
                else
                {
                    for (int i = 0; i < writes.Count; i++)
                    {
                        Dictionary<string, object> w = writes[i] as Dictionary<string, object>;
                        if (w == null) continue;
                        string sheetName = GetString(w, "sheetName", "");
                        string addr = StripSheetPrefix(GetString(w, "rangeAddress", "A1"));
                        dynamic ws = ResolveExcelWorksheet(wb, sheetName, false);
                        if (ws == null) continue;
                        dynamic range = GetResizedExcelRange(ws, addr, w);
                        ExcelSnapshotItem item = new ExcelSnapshotItem();
                        item.SheetName = (string)ws.Name;
                        item.RangeAddress = (string)range.Address[false, false];
                        item.FormulaMatrix = range.Formula;
                        lastExcelSnapshot.Add(item);
                    }
                }
                return lastExcelSnapshot.Count;
            }

            lastPptSnapshot = new List<List<string>>();
            dynamic pres = app.ActivePresentation;
            if (pres == null) return 0;
            dynamic slides = pres.Slides;
            int sc = (int)slides.Count;
            for (int i = 1; i <= sc; i++)
            {
                dynamic slide = slides[i];
                List<string> texts = new List<string>();
                try
                {
                    int shapeCount = (int)slide.Shapes.Count;
                    for (int j = 1; j <= shapeCount; j++)
                    {
                        dynamic sp = slide.Shapes[j];
                        try
                        {
                            if ((int)sp.HasTextFrame == -1 && (int)sp.TextFrame.HasText == -1)
                            {
                                texts.Add((string)(sp.TextFrame.TextRange.Text ?? ""));
                            }
                        }
                        catch
                        {
                        }
                    }
                }
                catch
                {
                }
                lastPptSnapshot.Add(texts);
            }
            return lastPptSnapshot.Count;
        }

        private static bool Rollback(object applicationObj, string hostApp)
        {
            dynamic app = applicationObj;
            if (hostApp == "word")
            {
                if (string.IsNullOrEmpty(lastWordSnapshotXml) && lastWordSnapshotText == null)
                {
                    return false;
                }
                dynamic doc = app.ActiveDocument;
                if (doc == null) return false;
                if (!string.IsNullOrEmpty(lastWordSnapshotXml))
                {
                    try
                    {
                        doc.Content.InsertXML(lastWordSnapshotXml);
                        return true;
                    }
                    catch
                    {
                    }
                }
                if (lastWordSnapshotText != null)
                {
                    doc.Content.Text = lastWordSnapshotText;
                    return true;
                }
                return false;
            }

            if (hostApp == "excel")
            {
                if (lastExcelSnapshot.Count == 0)
                {
                    return false;
                }
                dynamic wb = app.ActiveWorkbook;
                if (wb == null) return false;
                bool prevAlerts = true;
                bool prevScreen = true;
                try { prevAlerts = (bool)app.DisplayAlerts; } catch { }
                try { prevScreen = (bool)app.ScreenUpdating; } catch { }
                try
                {
                    try { app.DisplayAlerts = false; } catch { }
                    try { app.ScreenUpdating = false; } catch { }
                    for (int i = 0; i < lastExcelSnapshot.Count; i++)
                    {
                        ExcelSnapshotItem item = lastExcelSnapshot[i];
                        dynamic ws = ResolveExcelWorksheet(wb, item.SheetName, false);
                        if (ws == null) continue;
                        dynamic range = ws.Range[item.RangeAddress];
                        range.Formula = item.FormulaMatrix;
                    }
                    return true;
                }
                finally
                {
                    try { app.DisplayAlerts = prevAlerts; } catch { }
                    try { app.ScreenUpdating = prevScreen; } catch { }
                }
            }

            if (lastPptSnapshot.Count == 0)
            {
                return false;
            }
            dynamic pres = app.ActivePresentation;
            if (pres == null) return false;
            for (int i = 0; i < lastPptSnapshot.Count && i < (int)pres.Slides.Count; i++)
            {
                dynamic slide = pres.Slides[i + 1];
                List<string> texts = lastPptSnapshot[i];
                string title = texts.Count > 0 ? texts[0] : "";
                List<string> body = texts.Count > 1 ? texts.GetRange(1, texts.Count - 1) : new List<string>();
                WriteTextsToSlide(slide, title, body, null);
            }
            return true;
        }

        private static void ApplyProposal(
            object applicationObj,
            string hostApp,
            Dictionary<string, object> proposal,
            string modeOverride)
        {
            string actionType = GetString(proposal, "actionType", "");
            string effectiveMode = !string.IsNullOrEmpty(modeOverride)
                ? modeOverride
                : GetString(proposal, "applyMode", "direct");
            Dictionary<string, object> payload = GetDict(proposal, "payload") ?? new Dictionary<string, object>();

            if (hostApp == "word")
            {
                ApplyWordProposal(applicationObj, actionType, effectiveMode, payload);
                return;
            }
            if (hostApp == "excel")
            {
                ApplyExcelProposal(applicationObj, actionType, payload);
                return;
            }
            ApplyPowerPointProposal(applicationObj, actionType, payload);
        }

        private static void ApplyWordProposal(
            object applicationObj,
            string actionType,
            string effectiveMode,
            Dictionary<string, object> payload)
        {
            CaptureSnapshot(applicationObj, "word", null);
            dynamic app = applicationObj;
            dynamic doc = app.ActiveDocument;
            if (doc == null)
            {
                throw new InvalidOperationException("No active Word document is open.");
            }

            bool prevTrack = false;
            bool toggledTrack = false;
            int prevWordAlerts = -1;
            try
            {
                prevWordAlerts = Convert.ToInt32(app.DisplayAlerts);
                // wdAlertsNone = 0
                app.DisplayAlerts = 0;
            }
            catch
            {
            }

            if (effectiveMode == "track_changes")
            {
                try
                {
                    prevTrack = (bool)doc.TrackRevisions;
                    doc.TrackRevisions = true;
                    toggledTrack = true;
                }
                catch
                {
                }
            }

            try
            {
                string html = GetString(payload, "html", null);
                string content = GetString(payload, "content", "");

                if (actionType == "word_comment")
                {
                    string commentText = GetString(payload, "commentText", content);
                    doc.Comments.Add(app.Selection.Range, commentText);
                }
                else if (actionType == "word_insert_table")
                {
                    ArrayList rawRows = payload.ContainsKey("rows") ? payload["rows"] as ArrayList : null;
                    if (rawRows != null && rawRows.Count > 0)
                    {
                        int colCount = 1;
                        for (int r = 0; r < rawRows.Count; r++)
                        {
                            ArrayList rowArr = rawRows[r] as ArrayList;
                            if (rowArr != null && rowArr.Count > colCount)
                            {
                                colCount = rowArr.Count;
                            }
                        }
                        string loc = GetString(payload, "location", "end");
                        dynamic insertRange = doc.Content;
                        // wdCollapseStart = 1, wdCollapseEnd = 0
                        insertRange.Collapse(loc == "start" ? 1 : 0);
                        dynamic table = doc.Tables.Add(insertRange, rawRows.Count, colCount);
                        try { table.Borders.Enable = 1; } catch { }
                        for (int r = 0; r < rawRows.Count; r++)
                        {
                            ArrayList rowArr = rawRows[r] as ArrayList;
                            for (int c = 0; c < colCount; c++)
                            {
                                string cellText = (rowArr != null && c < rowArr.Count && rowArr[c] != null)
                                    ? rowArr[c].ToString()
                                    : "";
                                table.Cell(r + 1, c + 1).Range.Text = cellText;
                            }
                        }
                    }
                }
                else if (actionType == "word_find_replace")
                {
                    ArrayList pairs = payload.ContainsKey("replacements") ? payload["replacements"] as ArrayList : null;
                    if (pairs != null)
                    {
                        for (int i = 0; i < pairs.Count; i++)
                        {
                            Dictionary<string, object> pair = pairs[i] as Dictionary<string, object>;
                            if (pair == null) continue;
                            string find = GetString(pair, "find", "");
                            if (string.IsNullOrEmpty(find)) continue;
                            string replace = GetString(pair, "replace", "");
                            bool matchCase = GetBool(pair, "matchCase", false);
                            bool matchWholeWord = GetBool(pair, "matchWholeWord", false);

                            dynamic findObj = doc.Content.Find;
                            findObj.ClearFormatting();
                            findObj.Replacement.ClearFormatting();
                            // wdReplaceAll = 2
                            findObj.Execute(
                                find,
                                matchCase,
                                matchWholeWord,
                                false,
                                false,
                                false,
                                true,
                                1,
                                false,
                                replace,
                                2);
                        }
                    }
                }
                else if (actionType == "word_header_footer")
                {
                    string target = GetString(payload, "target", "header");
                    dynamic section = doc.Sections[1];
                    // wdHeaderFooterPrimary = 1
                    dynamic hf = target == "footer" ? section.Footers[1] : section.Headers[1];
                    WriteWordRange(hf.Range, content, html);
                }
                else if (actionType == "word_insert")
                {
                    dynamic r = app.Selection.Range;
                    // wdCollapseEnd = 0
                    r.Collapse(0);
                    WriteWordRange(r, content, html);
                }
                else if (actionType == "word_replace_all")
                {
                    WriteWordRange(doc.Content, content, html);
                }
                else
                {
                    WriteWordRange(app.Selection.Range, content, html);
                }
            }
            finally
            {
                if (toggledTrack)
                {
                    try { doc.TrackRevisions = prevTrack; } catch { }
                }
                if (prevWordAlerts != -1)
                {
                    try { app.DisplayAlerts = prevWordAlerts; } catch { }
                }
            }
        }

        private static void WriteWordRange(dynamic range, string content, string html)
        {
            if (!string.IsNullOrEmpty(html))
            {
                string tmpFile = Path.Combine(Path.GetTempPath(), "antigravity-word-" + Guid.NewGuid().ToString("N") + ".html");
                try
                {
                    string wrapped = "<html><head><meta charset=\"utf-8\"/></head><body>" + html + "</body></html>";
                    File.WriteAllText(tmpFile, wrapped, Encoding.UTF8);
                    range.InsertFile(tmpFile);
                    return;
                }
                catch
                {
                }
                finally
                {
                    try { if (File.Exists(tmpFile)) File.Delete(tmpFile); } catch { }
                }
            }
            range.Text = content ?? "";
        }

        private static void ApplyExcelProposal(
            object applicationObj,
            string actionType,
            Dictionary<string, object> payload)
        {
            dynamic app = applicationObj;
            dynamic wb = app.ActiveWorkbook;
            if (wb == null)
            {
                throw new InvalidOperationException("No active Excel workbook is open.");
            }

            bool prevAlerts = true;
            bool prevScreen = true;
            try { prevAlerts = (bool)app.DisplayAlerts; } catch { }
            try { prevScreen = (bool)app.ScreenUpdating; } catch { }
            try
            {
                try { app.DisplayAlerts = false; } catch { }
                try { app.ScreenUpdating = false; } catch { }
                ApplyExcelProposalCore(applicationObj, app, wb, actionType, payload);
            }
            finally
            {
                try { app.DisplayAlerts = prevAlerts; } catch { }
                try { app.ScreenUpdating = prevScreen; } catch { }
            }
        }

        private static bool MatrixContainsFormula(ArrayList rows)
        {
            if (rows == null) return false;
            for (int r = 0; r < rows.Count; r++)
            {
                ArrayList row = rows[r] as ArrayList;
                if (row == null) continue;
                for (int c = 0; c < row.Count; c++)
                {
                    string s = row[c] as string;
                    if (!string.IsNullOrEmpty(s) && s.StartsWith("=", StringComparison.Ordinal))
                    {
                        return true;
                    }
                }
            }
            return false;
        }

        private static void ApplyExcelProposalCore(
            object applicationObj,
            dynamic app,
            dynamic wb,
            string actionType,
            Dictionary<string, object> payload)
        {
            if (actionType == "excel_manage_sheet")
            {
                string op = GetString(payload, "operation", "");
                string sheetName = GetString(payload, "sheetName", "SheetBaru");
                int freezeRows = GetInt(payload, "freezeRows", 0);
                int freezeCols = GetInt(payload, "freezeColumns", 0);

                dynamic targetSheet = null;
                if (op == "add")
                {
                    targetSheet = wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
                    try { targetSheet.Name = sheetName; } catch { }
                    targetSheet.Activate();
                }
                else if (op == "rename")
                {
                    targetSheet = ResolveExcelWorksheet(wb, sheetName, false);
                    if (targetSheet != null)
                    {
                        targetSheet.Name = GetString(payload, "newName", sheetName);
                    }
                }
                else if (op == "copy")
                {
                    dynamic src = ResolveExcelWorksheet(wb, sheetName, false);
                    if (src != null)
                    {
                        src.Copy(Type.Missing, src);
                        targetSheet = wb.ActiveSheet;
                        string newName = GetString(payload, "newName", "");
                        if (!string.IsNullOrEmpty(newName))
                        {
                            try { targetSheet.Name = newName; } catch { }
                        }
                    }
                }
                else if (op == "delete")
                {
                    dynamic ws = ResolveExcelWorksheet(wb, sheetName, false);
                    if (ws != null)
                    {
                        ws.Delete();
                    }
                }
                else if (op == "freeze")
                {
                    targetSheet = ResolveExcelWorksheet(wb, sheetName, false) ?? wb.ActiveSheet;
                }

                if (targetSheet != null && (freezeRows > 0 || freezeCols > 0))
                {
                    try
                    {
                        targetSheet.Activate();
                        dynamic win = app.ActiveWindow;
                        win.FreezePanes = false;
                        win.SplitRow = freezeRows;
                        win.SplitColumn = freezeCols;
                        win.FreezePanes = true;
                    }
                    catch
                    {
                    }
                }
                return;
            }

            if (actionType == "excel_create_table")
            {
                string sheetName = GetString(payload, "sheetName", "");
                string addr = StripSheetPrefix(GetString(payload, "rangeAddress", "A1"));
                bool hasHeaders = GetBool(payload, "hasHeaders", true);
                string tableName = GetString(payload, "tableName", "");
                string style = GetString(payload, "style", "TableStyleMedium9");

                dynamic ws = ResolveExcelWorksheet(wb, sheetName, false) ?? wb.ActiveSheet;
                ws.Activate();
                // xlSrcRange = 1, xlYes = 1, xlNo = 2
                dynamic lo = ws.ListObjects.Add(1, ws.Range[addr], Type.Missing, hasHeaders ? 1 : 2);
                if (!string.IsNullOrEmpty(tableName))
                {
                    try { lo.Name = tableName; } catch { }
                }
                try { lo.TableStyle = style; } catch { }
                ws.Range[addr].Columns.AutoFit();
                return;
            }

            if (actionType == "excel_create_chart")
            {
                string sheetName = GetString(payload, "sheetName", "");
                string rawDataRange = GetString(payload, "dataRange", "A1:B5");
                string dataSheetName = "";
                int bangIdx = rawDataRange.IndexOf('!');
                if (bangIdx > 0)
                {
                    dataSheetName = rawDataRange.Substring(0, bangIdx).Trim('\'');
                }
                string dataRange = StripSheetPrefix(rawDataRange);
                string chartTypeName = GetString(payload, "chartType", "ColumnClustered");
                string title = GetString(payload, "title", "");
                string posCell = StripSheetPrefix(GetString(payload, "positionCell", ""));

                dynamic ws = ResolveExcelWorksheet(wb, sheetName, false) ?? wb.ActiveSheet;
                dynamic dataWs = !string.IsNullOrEmpty(dataSheetName)
                    ? (ResolveExcelWorksheet(wb, dataSheetName, false) ?? ws)
                    : ws;
                ws.Activate();
                double left = 260;
                double top = 20;
                if (!string.IsNullOrEmpty(posCell))
                {
                    try
                    {
                        dynamic posRange = ws.Range[posCell];
                        left = Convert.ToDouble(posRange.Left);
                        top = Convert.ToDouble(posRange.Top);
                    }
                    catch
                    {
                    }
                }

                dynamic chartObj = ws.ChartObjects().Add(left, top, 420, 260);
                dynamic chart = chartObj.Chart;
                chart.SetSourceData(dataWs.Range[dataRange]);
                try { chart.ChartType = MapExcelChartType(chartTypeName); } catch { }
                if (!string.IsNullOrEmpty(title))
                {
                    chart.HasTitle = true;
                    chart.ChartTitle.Text = title;
                }
                return;
            }

            if (actionType == "excel_clear_or_delete")
            {
                string sheetName = GetString(payload, "sheetName", "");
                string addr = StripSheetPrefix(GetString(payload, "rangeAddress", "A1"));
                ArrayList snapList = new ArrayList();
                Dictionary<string, object> sItem = new Dictionary<string, object>();
                sItem["sheetName"] = sheetName;
                sItem["rangeAddress"] = addr;
                snapList.Add(sItem);
                CaptureSnapshot(applicationObj, "excel", snapList);

                dynamic ws = ResolveExcelWorksheet(wb, sheetName, false) ?? wb.ActiveSheet;
                dynamic range = ws.Range[addr];
                string mode = GetString(payload, "mode", "clear_contents");
                if (mode == "clear_all")
                {
                    range.Clear();
                }
                else if (mode == "delete_rows")
                {
                    // xlShiftUp = -4162
                    range.EntireRow.Delete(-4162);
                }
                else if (mode == "delete_columns")
                {
                    // xlShiftToLeft = -4159
                    range.EntireColumn.Delete(-4159);
                }
                else
                {
                    range.ClearContents();
                }
                return;
            }

            if (actionType == "excel_sort_range")
            {
                string sheetName = GetString(payload, "sheetName", "");
                string addr = StripSheetPrefix(GetString(payload, "rangeAddress", "A1"));
                int colIdx = GetInt(payload, "columnIndex", 0);
                bool ascending = GetBool(payload, "ascending", true);
                bool hasHeaders = GetBool(payload, "hasHeaders", true);

                ArrayList snapList = new ArrayList();
                Dictionary<string, object> sItem = new Dictionary<string, object>();
                sItem["sheetName"] = sheetName;
                sItem["rangeAddress"] = addr;
                snapList.Add(sItem);
                CaptureSnapshot(applicationObj, "excel", snapList);

                dynamic ws = ResolveExcelWorksheet(wb, sheetName, false) ?? wb.ActiveSheet;
                dynamic range = ws.Range[addr];
                dynamic keyCol = range.Columns[colIdx + 1];
                // xlAscending = 1, xlDescending = 2; xlYes = 1, xlNo = 2
                range.Sort(
                    keyCol,
                    ascending ? 1 : 2,
                    Type.Missing,
                    Type.Missing,
                    1,
                    Type.Missing,
                    1,
                    hasHeaders ? 1 : 2);
                return;
            }

            if (actionType == "excel_conditional_format")
            {
                string sheetName = GetString(payload, "sheetName", "");
                string addr = StripSheetPrefix(GetString(payload, "rangeAddress", "A1"));
                string ruleType = GetString(payload, "ruleType", "cell_value");
                string fillColor = GetString(payload, "fillColor", "#FCE4D6");
                string fontColor = GetString(payload, "fontColor", "#9C0006");

                dynamic ws = ResolveExcelWorksheet(wb, sheetName, false) ?? wb.ActiveSheet;
                dynamic range = ws.Range[addr];
                if (ruleType == "color_scale")
                {
                    range.FormatConditions.AddColorScale(3);
                }
                else if (ruleType == "data_bar")
                {
                    range.FormatConditions.AddDatabar();
                }
                else
                {
                    int opCode = MapExcelOperator(GetString(payload, "operator", "GreaterThan"));
                    string f1 = GetString(payload, "formula1", "0");
                    string f2 = GetString(payload, "formula2", "");
                    // xlCellValue = 1
                    dynamic fc = !string.IsNullOrEmpty(f2)
                        ? range.FormatConditions.Add(1, opCode, f1, f2)
                        : range.FormatConditions.Add(1, opCode, f1);
                    try { fc.Interior.Color = HexToOle(fillColor); } catch { }
                    try { fc.Font.Color = HexToOle(fontColor); } catch { }
                }
                return;
            }

            ArrayList writes = payload.ContainsKey("writes") ? payload["writes"] as ArrayList : null;
            if (writes == null || writes.Count == 0)
            {
                return;
            }

            CaptureSnapshot(applicationObj, "excel", writes);

            dynamic lastRange = null;
            for (int i = 0; i < writes.Count; i++)
            {
                Dictionary<string, object> w = writes[i] as Dictionary<string, object>;
                if (w == null) continue;

                string sheetName = GetString(w, "sheetName", "");
                dynamic ws = ResolveExcelWorksheet(wb, sheetName, true);
                ws.Activate();

                string cleanAddr = StripSheetPrefix(GetString(w, "rangeAddress", "A1"));
                dynamic range = GetResizedExcelRange(ws, cleanAddr, w);
                bool willMerge = GetBool(w, "merge", false);
                if (willMerge)
                {
                    try { range.UnMerge(); } catch { }
                }

                if (w.ContainsKey("values") && w["values"] is ArrayList)
                {
                    ArrayList valRows = (ArrayList)w["values"];
                    object[,] valGrid = ToObjectGrid(valRows);
                    if (valGrid != null)
                    {
                        if (MatrixContainsFormula(valRows))
                        {
                            range.Formula = valGrid;
                        }
                        else
                        {
                            range.Value2 = valGrid;
                        }
                    }
                }
                if (w.ContainsKey("formulas") && w["formulas"] is ArrayList)
                {
                    object[,] formGrid = ToObjectGrid((ArrayList)w["formulas"]);
                    if (formGrid != null)
                    {
                        range.Formula = formGrid;
                    }
                }
                if (w.ContainsKey("numberFormat"))
                {
                    if (w["numberFormat"] is ArrayList)
                    {
                        object[,] nfGrid = ToObjectGrid((ArrayList)w["numberFormat"]);
                        if (nfGrid != null)
                        {
                            range.NumberFormat = nfGrid;
                        }
                    }
                    else if (w["numberFormat"] is string)
                    {
                        try { range.NumberFormat = (string)w["numberFormat"]; } catch { }
                    }
                }
                if (w.ContainsKey("bold") && w["bold"] != null)
                {
                    range.Font.Bold = Convert.ToBoolean(w["bold"]);
                }
                if (w.ContainsKey("italic") && w["italic"] != null)
                {
                    range.Font.Italic = Convert.ToBoolean(w["italic"]);
                }
                if (w.ContainsKey("fontSize") && w["fontSize"] != null)
                {
                    range.Font.Size = Convert.ToDouble(w["fontSize"]);
                }
                string fontName = GetString(w, "fontName", "");
                if (!string.IsNullOrEmpty(fontName))
                {
                    range.Font.Name = fontName;
                }
                string fillColor = GetString(w, "fillColor", "");
                if (!string.IsNullOrEmpty(fillColor))
                {
                    try { range.Interior.Color = HexToOle(fillColor); } catch { }
                }
                string fontColor = GetString(w, "fontColor", "");
                if (!string.IsNullOrEmpty(fontColor))
                {
                    try { range.Font.Color = HexToOle(fontColor); } catch { }
                }
                string hAlign = GetString(w, "horizontalAlignment", "");
                if (!string.IsNullOrEmpty(hAlign))
                {
                    // xlLeft = -4131, xlCenter = -4108, xlRight = -4152
                    if (hAlign.Equals("Center", StringComparison.OrdinalIgnoreCase)) range.HorizontalAlignment = -4108;
                    else if (hAlign.Equals("Right", StringComparison.OrdinalIgnoreCase)) range.HorizontalAlignment = -4152;
                    else if (hAlign.Equals("Left", StringComparison.OrdinalIgnoreCase)) range.HorizontalAlignment = -4131;
                }
                string vAlign = GetString(w, "verticalAlignment", "");
                if (!string.IsNullOrEmpty(vAlign))
                {
                    // xlTop = -4160, xlCenter = -4108, xlBottom = -4107
                    if (vAlign.Equals("Top", StringComparison.OrdinalIgnoreCase)) range.VerticalAlignment = -4160;
                    else if (vAlign.Equals("Center", StringComparison.OrdinalIgnoreCase)) range.VerticalAlignment = -4108;
                    else if (vAlign.Equals("Bottom", StringComparison.OrdinalIgnoreCase)) range.VerticalAlignment = -4107;
                }
                if (w.ContainsKey("wrapText") && w["wrapText"] != null)
                {
                    range.WrapText = Convert.ToBoolean(w["wrapText"]);
                }
                if (GetBool(w, "borders", false))
                {
                    try
                    {
                        // xlContinuous = 1, xlThin = 2
                        range.Borders.LineStyle = 1;
                        range.Borders.Weight = 2;
                    }
                    catch
                    {
                    }
                }
                if (GetBool(w, "merge", false))
                {
                    try { range.Merge(false); } catch { }
                }
                if (GetBool(w, "autoFit", true))
                {
                    try { range.Columns.AutoFit(); } catch { }
                }
                lastRange = range;
            }

            if (lastRange != null)
            {
                try { lastRange.Select(); } catch { }
            }
        }

        private static void ApplyPowerPointProposal(
            object applicationObj,
            string actionType,
            Dictionary<string, object> payload)
        {
            CaptureSnapshot(applicationObj, "powerpoint", null);
            dynamic app = applicationObj;
            dynamic pres = app.ActivePresentation;
            if (pres == null)
            {
                throw new InvalidOperationException("No active PowerPoint presentation is open.");
            }

            int prevPptAlerts = -1;
            try
            {
                prevPptAlerts = Convert.ToInt32(app.DisplayAlerts);
                // ppAlertsNone = 1
                app.DisplayAlerts = 1;
            }
            catch
            {
            }

            try
            {
                dynamic slides = pres.Slides;
                ArrayList edits = payload.ContainsKey("slides") ? payload["slides"] as ArrayList : null;

                if (actionType == "ppt_create_slide")
                {
                    int itemCount = edits != null ? edits.Count : 0;
                    if (itemCount == 0)
                    {
                        // ppLayoutText = 2
                        slides.Add((int)slides.Count + 1, 2);
                        return;
                    }
                    for (int i = 0; i < itemCount; i++)
                    {
                        Dictionary<string, object> edit = edits[i] as Dictionary<string, object>;
                        // ppLayoutText = 2
                        dynamic newSlide = slides.Add((int)slides.Count + 1, 2);
                        if (edit != null)
                        {
                            ApplyFullSlideEdit(newSlide, edit);
                        }
                    }
                    return;
                }

                if (actionType == "ppt_delete_slide")
                {
                    int targetIdx = GetInt(payload, "slideIndex", 0);
                    if (targetIdx <= 0 && edits != null && edits.Count > 0)
                    {
                        Dictionary<string, object> first = edits[0] as Dictionary<string, object>;
                        if (first != null) targetIdx = GetInt(first, "slideIndex", 1);
                    }
                    if (targetIdx >= 1 && targetIdx <= (int)slides.Count)
                    {
                        slides[targetIdx].Delete();
                    }
                    return;
                }

                if (actionType == "ppt_add_shapes")
                {
                    int targetIdx = GetInt(payload, "slideIndex", 1);
                    if (targetIdx >= 1 && targetIdx <= (int)slides.Count)
                    {
                        ApplyFullSlideEdit(slides[targetIdx], payload);
                    }
                    return;
                }

                if (actionType == "ppt_update_notes")
                {
                    int targetIdx = GetInt(payload, "slideIndex", 1);
                    string notes = GetString(payload, "notes", "");
                    if (targetIdx >= 1 && targetIdx <= (int)slides.Count)
                    {
                        dynamic slide = slides[targetIdx];
                        try
                        {
                            dynamic notesPage = slide.NotesPage;
                            int count = (int)notesPage.Shapes.Placeholders.Count;
                            for (int j = 1; j <= count; j++)
                            {
                                dynamic ph = notesPage.Shapes.Placeholders[j];
                                // ppPlaceholderBody = 2
                                if ((int)ph.PlaceholderFormat.Type == 2)
                                {
                                    ph.TextFrame.TextRange.Text = notes;
                                    break;
                                }
                            }
                        }
                        catch
                        {
                        }
                    }
                    return;
                }

                if (edits != null)
                {
                    for (int i = 0; i < edits.Count; i++)
                    {
                        Dictionary<string, object> edit = edits[i] as Dictionary<string, object>;
                        if (edit == null) continue;
                        int slideIndex = GetInt(edit, "slideIndex", 1);
                        if (slideIndex >= 1 && slideIndex <= (int)slides.Count)
                        {
                            ApplyFullSlideEdit(slides[slideIndex], edit);
                        }
                    }
                }
            }
            finally
            {
                if (prevPptAlerts != -1)
                {
                    try { app.DisplayAlerts = prevPptAlerts; } catch { }
                }
            }
        }

        private static void ApplyFullSlideEdit(dynamic slide, Dictionary<string, object> edit)
        {
            if (edit.ContainsKey("title") || edit.ContainsKey("bodyParagraphs"))
            {
                string title = GetString(edit, "title", "");
                List<string> bodyParagraphs = new List<string>();
                if (edit.ContainsKey("bodyParagraphs") && edit["bodyParagraphs"] is ArrayList)
                {
                    ArrayList bp = (ArrayList)edit["bodyParagraphs"];
                    for (int i = 0; i < bp.Count; i++)
                    {
                        if (bp[i] != null) bodyParagraphs.Add(bp[i].ToString());
                    }
                }
                WriteTextsToSlide(slide, title, bodyParagraphs, edit);
            }

            if (edit.ContainsKey("shapes") && edit["shapes"] is ArrayList)
            {
                ArrayList shapeList = (ArrayList)edit["shapes"];
                for (int i = 0; i < shapeList.Count; i++)
                {
                    Dictionary<string, object> sp = shapeList[i] as Dictionary<string, object>;
                    if (sp == null) continue;

                    string spType = GetString(sp, "type", "textbox");
                    float left = (float)GetDouble(sp, "left", 48);
                    float top = (float)GetDouble(sp, "top", 48);
                    float width = (float)GetDouble(sp, "width", 220);
                    float height = (float)GetDouble(sp, "height", 80);
                    string text = GetString(sp, "text", "");

                    dynamic shape;
                    if (spType == "roundRectangle")
                    {
                        // msoShapeRoundedRectangle = 5
                        shape = slide.Shapes.AddShape(5, left, top, width, height);
                    }
                    else if (spType == "rectangle")
                    {
                        // msoShapeRectangle = 1
                        shape = slide.Shapes.AddShape(1, left, top, width, height);
                    }
                    else
                    {
                        // msoTextOrientationHorizontal = 1
                        shape = slide.Shapes.AddTextbox(1, left, top, width, height);
                    }

                    if (!string.IsNullOrEmpty(text))
                    {
                        shape.TextFrame.TextRange.Text = text;
                    }
                    string fillColor = GetString(sp, "fillColor", "");
                    if (!string.IsNullOrEmpty(fillColor))
                    {
                        try { shape.Fill.Solid(); shape.Fill.ForeColor.RGB = HexToOle(fillColor); } catch { }
                    }
                    string fontColor = GetString(sp, "fontColor", "");
                    if (!string.IsNullOrEmpty(fontColor))
                    {
                        try { shape.TextFrame.TextRange.Font.Color.RGB = HexToOle(fontColor); } catch { }
                    }
                    if (sp.ContainsKey("fontSize") && sp["fontSize"] != null)
                    {
                        try { shape.TextFrame.TextRange.Font.Size = (float)Convert.ToDouble(sp["fontSize"]); } catch { }
                    }
                    if (sp.ContainsKey("bold") && sp["bold"] != null)
                    {
                        try { shape.TextFrame.TextRange.Font.Bold = Convert.ToBoolean(sp["bold"]) ? -1 : 0; } catch { }
                    }
                }
            }

            Dictionary<string, object> tableSpec = GetDict(edit, "table");
            if (tableSpec != null && tableSpec.ContainsKey("rows") && tableSpec["rows"] is ArrayList)
            {
                ArrayList rows = (ArrayList)tableSpec["rows"];
                if (rows.Count > 0)
                {
                    int colCount = 1;
                    for (int r = 0; r < rows.Count; r++)
                    {
                        ArrayList row = rows[r] as ArrayList;
                        if (row != null && row.Count > colCount) colCount = row.Count;
                    }
                    float left = (float)GetDouble(tableSpec, "left", 48);
                    float top = (float)GetDouble(tableSpec, "top", 120);
                    float width = (float)GetDouble(tableSpec, "width", 620);
                    float height = (float)GetDouble(tableSpec, "height", Math.Min(320, rows.Count * 36));
                    dynamic tableShape = slide.Shapes.AddTable(rows.Count, colCount, left, top, width, height);
                    dynamic tbl = tableShape.Table;
                    for (int r = 0; r < rows.Count; r++)
                    {
                        ArrayList row = rows[r] as ArrayList;
                        for (int c = 0; c < colCount; c++)
                        {
                            string cellVal = (row != null && c < row.Count && row[c] != null) ? row[c].ToString() : "";
                            tbl.Cell(r + 1, c + 1).Shape.TextFrame.TextRange.Text = cellVal;
                        }
                    }
                }
            }
        }

        private static void WriteTextsToSlide(
            dynamic slide,
            string title,
            List<string> bodyParagraphs,
            Dictionary<string, object> style)
        {
            List<dynamic> textShapes = new List<dynamic>();
            int shapeCount = (int)slide.Shapes.Count;
            for (int j = 1; j <= shapeCount; j++)
            {
                dynamic sp = slide.Shapes[j];
                try
                {
                    if ((int)sp.HasTextFrame == -1)
                    {
                        textShapes.Add(sp);
                    }
                }
                catch
                {
                }
            }

            if (textShapes.Count == 0)
            {
                List<string> all = new List<string>();
                if (!string.IsNullOrEmpty(title)) all.Add(title);
                if (bodyParagraphs != null) all.AddRange(bodyParagraphs);
                dynamic added = slide.Shapes.AddTextbox(1, 48F, 48F, 620F, 360F);
                added.TextFrame.TextRange.Text = string.Join("\r", all.ToArray());
                return;
            }

            if (!string.IsNullOrEmpty(title) && textShapes.Count >= 1)
            {
                dynamic tr = textShapes[0].TextFrame.TextRange;
                tr.Text = title;
                if (style != null)
                {
                    string tc = GetString(style, "titleColor", "");
                    if (!string.IsNullOrEmpty(tc))
                    {
                        try { tr.Font.Color.RGB = HexToOle(tc); } catch { }
                    }
                    if (style.ContainsKey("titleFontSize") && style["titleFontSize"] != null)
                    {
                        try { tr.Font.Size = (float)Convert.ToDouble(style["titleFontSize"]); } catch { }
                    }
                }
            }

            if (bodyParagraphs != null && bodyParagraphs.Count > 0)
            {
                dynamic bodyShape = textShapes.Count >= 2
                    ? textShapes[1]
                    : (string.IsNullOrEmpty(title) ? textShapes[0] : null);
                if (bodyShape != null)
                {
                    dynamic tr = bodyShape.TextFrame.TextRange;
                    tr.Text = string.Join("\r", bodyParagraphs.ToArray());
                    if (style != null)
                    {
                        string bc = GetString(style, "bodyColor", "");
                        if (!string.IsNullOrEmpty(bc))
                        {
                            try { tr.Font.Color.RGB = HexToOle(bc); } catch { }
                        }
                        if (style.ContainsKey("bodyFontSize") && style["bodyFontSize"] != null)
                        {
                            try { tr.Font.Size = (float)Convert.ToDouble(style["bodyFontSize"]); } catch { }
                        }
                    }
                }
            }
        }

        private static void FormatExcelRange(
            dynamic range,
            int maxRows,
            int maxCols,
            out List<string> lines,
            out bool truncated)
        {
            lines = new List<string>();
            int firstRow = (int)range.Row;
            int firstCol = (int)range.Column;
            int totalRows = (int)range.Rows.Count;
            int totalCols = (int)range.Columns.Count;
            truncated = totalRows > maxRows || totalCols > maxCols;

            object rawVals = range.Value2;
            object rawForms = range.Formula;

            int rowLimit = Math.Min(totalRows, maxRows);
            int colLimit = Math.Min(totalCols, maxCols);

            for (int r = 0; r < rowLimit; r++)
            {
                List<string> rowCells = new List<string>();
                for (int c = 0; c < colLimit; c++)
                {
                    object val = GetCellAt(rawVals, r, c);
                    object form = GetCellAt(rawForms, r, c);
                    string formStr = form != null ? form.ToString() : "";
                    bool hasFormula = formStr.StartsWith("=", StringComparison.Ordinal);
                    bool isEmpty = val == null || val.ToString() == "";
                    if (isEmpty && !hasFormula)
                    {
                        continue;
                    }
                    string coord = ColIndexToLetter(firstCol - 1 + c) + (firstRow + r).ToString();
                    string valStr = val is string
                        ? ("\"" + val.ToString().Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"")
                        : (val != null ? val.ToString() : "");
                    rowCells.Add(hasFormula
                        ? string.Format("{0}={1} (formula: {2})", coord, valStr, formStr)
                        : string.Format("{0}={1}", coord, valStr));
                }
                if (rowCells.Count > 0)
                {
                    lines.Add("Row " + (firstRow + r) + ": " + string.Join(" | ", rowCells.ToArray()));
                }
            }
        }

        private static object GetCellAt(object matrixOrScalar, int r0, int c0)
        {
            Array arr = matrixOrScalar as Array;
            if (arr != null && arr.Rank == 2)
            {
                int lb0 = arr.GetLowerBound(0);
                int lb1 = arr.GetLowerBound(1);
                if (r0 <= arr.GetUpperBound(0) - lb0 && c0 <= arr.GetUpperBound(1) - lb1)
                {
                    return arr.GetValue(lb0 + r0, lb1 + c0);
                }
                return null;
            }
            if (r0 == 0 && c0 == 0)
            {
                return matrixOrScalar;
            }
            return null;
        }

        private static object[,] ToObjectGrid(ArrayList rows)
        {
            if (rows == null || rows.Count == 0)
            {
                return null;
            }
            int colCount = 1;
            for (int r = 0; r < rows.Count; r++)
            {
                ArrayList row = rows[r] as ArrayList;
                if (row != null && row.Count > colCount)
                {
                    colCount = row.Count;
                }
            }
            object[,] grid = new object[rows.Count, colCount];
            for (int r = 0; r < rows.Count; r++)
            {
                ArrayList row = rows[r] as ArrayList;
                for (int c = 0; c < colCount; c++)
                {
                    grid[r, c] = (row != null && c < row.Count) ? row[c] : null;
                }
            }
            return grid;
        }

        private static dynamic ResolveExcelWorksheet(dynamic wb, string sheetName, bool createIfMissing)
        {
            if (string.IsNullOrEmpty(sheetName))
            {
                return wb.ActiveSheet;
            }
            int count = (int)wb.Worksheets.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic ws = wb.Worksheets[i];
                if (string.Equals((string)ws.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    return ws;
                }
            }
            if (!createIfMissing)
            {
                return null;
            }
            dynamic added = wb.Worksheets.Add(Type.Missing, wb.Worksheets[count]);
            try { added.Name = sheetName; } catch { }
            return added;
        }

        private static dynamic GetResizedExcelRange(dynamic ws, string cleanAddr, Dictionary<string, object> w)
        {
            dynamic range = ws.Range[cleanAddr];
            if (!cleanAddr.Contains(":"))
            {
                ArrayList matrix = null;
                if (w.ContainsKey("values") && w["values"] is ArrayList) matrix = (ArrayList)w["values"];
                else if (w.ContainsKey("formulas") && w["formulas"] is ArrayList) matrix = (ArrayList)w["formulas"];

                if (matrix != null && matrix.Count > 0)
                {
                    int rows = matrix.Count;
                    ArrayList firstRow = matrix[0] as ArrayList;
                    int cols = Math.Max(1, firstRow != null ? firstRow.Count : 1);
                    if (rows > 1 || cols > 1)
                    {
                        range = range.Resize[rows, cols];
                    }
                }
            }
            return range;
        }

        private static string ColIndexToLetter(int index)
        {
            string col = "";
            int n = index;
            while (n >= 0)
            {
                col = ((char)((n % 26) + 65)).ToString() + col;
                n = (n / 26) - 1;
            }
            return col;
        }

        private static string StripSheetPrefix(string address)
        {
            int idx = address.IndexOf('!');
            return idx >= 0 ? address.Substring(idx + 1) : address;
        }

        private static string CleanWordText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return "";
            }
            return text.Replace("\r\n", "\n").Replace("\r", "\n").Replace("\a", "");
        }

        private static int EstimateTokens(string text)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            return (int)Math.Ceiling(text.Length / 4.0);
        }

        private static int HexToOle(string hex)
        {
            Color c = ColorTranslator.FromHtml(hex);
            return ColorTranslator.ToOle(c);
        }

        private static int MapExcelChartType(string name)
        {
            string n = (name ?? "").ToLowerInvariant();
            if (n.Contains("barclustered")) return 57;
            if (n.Contains("line")) return 4;
            if (n.Contains("pie")) return 5;
            if (n.Contains("area")) return 1;
            if (n.Contains("xyscatter") || n.Contains("scatter")) return -4169;
            // xlColumnClustered = 51
            return 51;
        }

        private static int MapExcelOperator(string op)
        {
            string o = (op ?? "").ToLowerInvariant();
            if (o == "between") return 1;
            if (o == "notbetween") return 2;
            if (o == "equalto") return 3;
            if (o == "notequalto") return 4;
            if (o == "lessthan") return 6;
            if (o == "greaterthanorequal") return 7;
            if (o == "lessthanorequal") return 8;
            // xlGreater = 5
            return 5;
        }

        private static Dictionary<string, object> GetDict(Dictionary<string, object> d, string key)
        {
            object v;
            if (d != null && d.TryGetValue(key, out v))
            {
                return v as Dictionary<string, object>;
            }
            return null;
        }

        private static string GetString(Dictionary<string, object> d, string key, string fallback)
        {
            object v;
            if (d != null && d.TryGetValue(key, out v) && v != null)
            {
                return v.ToString();
            }
            return fallback;
        }

        private static int GetInt(Dictionary<string, object> d, string key, int fallback)
        {
            object v;
            if (d != null && d.TryGetValue(key, out v) && v != null)
            {
                try { return Convert.ToInt32(v); } catch { }
            }
            return fallback;
        }

        private static double GetDouble(Dictionary<string, object> d, string key, double fallback)
        {
            object v;
            if (d != null && d.TryGetValue(key, out v) && v != null)
            {
                try { return Convert.ToDouble(v); } catch { }
            }
            return fallback;
        }

        private static bool GetBool(Dictionary<string, object> d, string key, bool fallback)
        {
            object v;
            if (d != null && d.TryGetValue(key, out v) && v != null)
            {
                try { return Convert.ToBoolean(v); } catch { }
            }
            return fallback;
        }
    }
}
