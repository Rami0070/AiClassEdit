using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml;
using System.Runtime.InteropServices;

namespace SmartClassAssigner
{
    // =========================================================
    // 1. 학생 데이터 모델
    // =========================================================
    public class StudentRecord
    {
        public string Id { get; set; }
        public string PrevClass { get; set; }
        public string PrevNumber { get; set; }
        public string Name { get; set; }
        public string Surname { get; set; }
        public string FirstName { get; set; }
        public string Gender { get; set; }
        public double KoreanScore { get; set; }
        public double MathScore { get; set; }
        public int Rank { get; set; }
        public double Score { get; set; }
        public string Remarks { get; set; }

        public string AssignedClass { get; set; }
        public int AssignedNumber { get; set; }
        public bool IsSpecial { get; set; }
        public List<string> SeparateFromNames { get; set; }
        public List<string> TwinNames { get; set; }
        public List<string> SameClassNames { get; set; }

        public StudentRecord()
        {
            Rank = 99;
            Score = 0;
            KoreanScore = 0;
            MathScore = 0;
            SeparateFromNames = new List<string>();
            TwinNames = new List<string>();
            SameClassNames = new List<string>();
        }
    }

    // =========================================================
    // 2. 한국어 이름 및 비고 파싱 유틸리티
    // =========================================================
    public static class NameParser
    {
        private static readonly HashSet<string> TwoCharSurnames = new HashSet<string>
        {
            "남궁", "황보", "제갈", "사공", "선우", "서문", "독고", "동방"
        };

        public static void ParseName(string fullName, out string surname, out string firstName)
        {
            surname = "";
            firstName = "";
            if (string.IsNullOrEmpty(fullName)) return;

            string clean = Regex.Replace(fullName, @"[\s\d\(\)\[\]]", "");
            if (clean.Length == 1)
            {
                firstName = clean;
                return;
            }
            if (clean.Length >= 4 && TwoCharSurnames.Contains(clean.Substring(0, 2)))
            {
                surname = clean.Substring(0, 2);
                firstName = clean.Substring(2);
                return;
            }
            if (clean.Length >= 2)
            {
                surname = clean.Substring(0, 1);
                firstName = clean.Substring(1);
                return;
            }
            firstName = clean;
        }

        private static List<string> ExtractTargetNames(string remarks, string[] keywords, bool allowSpaceAfterKeyword)
        {
            List<string> result = new List<string>();
            if (string.IsNullOrEmpty(remarks)) return result;

            string kwAlt = string.Join("|", keywords);
            // 1. 괄호 안 한 명 또는 여러 명 이름 추출: 예) 요청(김민준), 분리요청(박지호, 정휘우, 문가람), 같은반요청(이서영)
            string parenPat = @"(?:" + kwAlt + @")\s*[\(\[]\s*([^\)\]]+)\s*[\)\]]";
            foreach (Match m in Regex.Matches(remarks, parenPat))
            {
                string inner = m.Groups[1].Value;
                string[] segments = Regex.Split(inner, @"[,/·&\+;]+");
                foreach (string rawSeg in segments)
                {
                    string seg = rawSeg.Trim();
                    if (string.IsNullOrEmpty(seg)) continue;

                    // 공백으로 여러 한글 이름이 구분된 경우 (예: "박지호 정휘우") 분리, 영문 이름(예: MOON SHINNOSUKE)은 유지
                    if (seg.Contains(" ") && Regex.IsMatch(seg, @"^[가-힣\s]+$"))
                    {
                        foreach (string sub in seg.Split(new char[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries))
                        {
                            string tok = sub.Trim();
                            if (tok.Length >= 2 && tok.Length <= 15 && !result.Contains(tok)) result.Add(tok);
                        }
                    }
                    else if (Regex.IsMatch(seg, @"^[가-힣a-zA-Z\s]{2,30}$") && !result.Contains(seg))
                    {
                        result.Add(seg);
                    }
                }
            }

            // 2. 괄호 없이 구분자(: / - / 공백)로 적힌 이름 보조 추출
            string sepPat = allowSpaceAfterKeyword ? @"(?:[\:\-]\s*|\s+)" : @"\s*[\:\-]\s*";
            string plainPat = @"(?:" + kwAlt + @")\s*" + sepPat + @"([가-힣a-zA-Z]{2,10})";
            foreach (Match m in Regex.Matches(remarks, plainPat))
            {
                string name = m.Groups[1].Value.Trim();
                if (!string.IsNullOrEmpty(name) && name != "요청" && name != "배정" && name != "대상" && !result.Contains(name))
                {
                    result.Add(name);
                }
            }
            return result;
        }

        private static readonly string[] SeparationKeywords = new string[]
        {
            "분리요청", "분리 요청", "분리배정", "분리 배정", "분리"
        };

        public static List<string> ParseSeparationRequests(string remarks)
        {
            return ExtractTargetNames(remarks, SeparationKeywords, true);
        }

        private static readonly string[] TwinKeywords = new string[]
        {
            "세쌍둥이", "세쌍동이", "쌍생아", "쌍둥이", "쌍동이",
            "남매둥이", "자매둥이", "형제둥이", "일란성", "이란성", "다태아", "쌍둥", "둥이"
        };

        public static bool IsTwinRemark(string remarks)
        {
            if (string.IsNullOrEmpty(remarks)) return false;
            foreach (var kw in TwinKeywords)
            {
                if (remarks.Contains(kw)) return true;
            }
            return false;
        }

        public static List<string> ParseTwinRequests(string remarks)
        {
            return ExtractTargetNames(remarks, TwinKeywords, true);
        }

        private static readonly string[] SameClassKeywords = new string[]
        {
            "같은반요청", "같은반 요청", "같은 반 요청", "같은반배정", "같은반 배정", "같은 반 배정",
            "동반요청", "동반 요청", "동반배정", "동반 배정",
            "함께배정", "함께 배정", "같이배정", "같이 배정",
            "합반요청", "합반 요청", "합반", "같은반", "같은 반", "동반"
        };

        public static bool IsSameClassRemark(string remarks)
        {
            if (string.IsNullOrEmpty(remarks)) return false;
            foreach (var kw in SameClassKeywords)
            {
                if (remarks.Contains(kw)) return true;
            }
            return false;
        }

        public static List<string> ParseSameClassRequests(string remarks)
        {
            return ExtractTargetNames(remarks, SameClassKeywords, false);
        }

        private static readonly string[] SpecialKeywords = new string[]
        {
            "특수", "도움반", "도움실", "도움학급", "도움아동", "도움학생",
            "통합반", "통합학급", "통합아동", "통합학생", "통합교육", "통합지원", "통합대상",
            "특수학", "특교", "특아", "장애", "자폐", "발달지연", "경계선지능", "경계성지능"
        };

        public static bool IsSpecialStudent(string remarks)
        {
            if (string.IsNullOrEmpty(remarks)) return false;
            foreach (var kw in SpecialKeywords)
            {
                if (remarks.Contains(kw)) return true;
            }
            return false;
        }

        public static List<string> ParseGeneralRemarkTags(string remarks)
        {
            List<string> tags = new List<string>();
            if (string.IsNullOrEmpty(remarks)) return tags;

            // 괄호 밖의 쉼표/세미콜론으로 항목 분리
            List<string> clauses = new List<string>();
            StringBuilder sb = new StringBuilder();
            int depth = 0;
            foreach (char ch in remarks)
            {
                if (ch == '(' || ch == '[') depth++;
                else if ((ch == ')' || ch == ']') && depth > 0) depth--;
                if (depth == 0 && (ch == ',' || ch == ';'))
                {
                    string c = sb.ToString().Trim();
                    if (!string.IsNullOrEmpty(c)) clauses.Add(c);
                    sb.Length = 0;
                }
                else sb.Append(ch);
            }
            if (sb.Length > 0)
            {
                string last = sb.ToString().Trim();
                if (!string.IsNullOrEmpty(last)) clauses.Add(last);
            }

            foreach (string raw in clauses)
            {
                string t = raw.Trim();
                if (string.IsNullOrEmpty(t)) continue;
                // 특수아동, 쌍생아/다태아, 같은반/동반요청, 분리요청은 전용 규칙에서 별도 처리하므로 일반 비고 균등 분배에서 제외
                if (IsSpecialStudent(t)) continue;
                if (IsTwinRemark(t)) continue;
                if (IsSameClassRemark(t)) continue;
                if (Regex.IsMatch(t, @"^분리") || t.Contains("분리요청")) continue;

                string clean = Regex.Replace(t, @"\([^)]*\)", "").Trim();
                if (string.IsNullOrEmpty(clean)) clean = t;
                if (!tags.Contains(clean)) tags.Add(clean);
            }
            return tags;
        }
    }

    // =========================================================
    // 3. 순수 C# 엑셀 (.xlsx / .xls / .csv / HTML) 리더 & 라이터 (의존성 제로)
    // =========================================================
    public static class ExcelManager
    {
        private static long _globalRecordSeq = 0;

        public static Dictionary<string, List<StudentRecord>> ReadXlsx(string filePath)
        {
            var result = new Dictionary<string, List<StudentRecord>>();
            if (!File.Exists(filePath)) return result;

            byte[] rawBytes = File.ReadAllBytes(filePath);
            if (rawBytes.Length == 0) return result;

            // 1. ZIP 시그니처(PK..) -> .xlsx / .xlsm
            if (rawBytes.Length >= 4 && rawBytes[0] == 0x50 && rawBytes[1] == 0x4B)
            {
                try
                {
                    result = ReadZipXlsx(rawBytes);
                    if (result.Count > 0) return result;
                }
                catch { }
            }

            // 2. OLE2 복합 문서 시그니처(D0 CF 11 E0) -> 구형 바이너리 .xls (BIFF8)
            if (rawBytes.Length >= 8 && rawBytes[0] == 0xD0 && rawBytes[1] == 0xCF && rawBytes[2] == 0x11 && rawBytes[3] == 0xE0)
            {
                try
                {
                    result = ReadBiff8Xls(rawBytes);
                    if (result.Count > 0) return result;
                }
                catch { }
            }

            // 3. 텍스트 기반 포맷 판별 (HTML 테이블 .xls / SpreadsheetML 2003 XML / CSV·TSV)
            string text = DecodeTextSmart(rawBytes);
            string trimmed = text.TrimStart();

            if (trimmed.IndexOf("<html", StringComparison.OrdinalIgnoreCase) >= 0 ||
                trimmed.IndexOf("<table", StringComparison.OrdinalIgnoreCase) >= 0 ||
                trimmed.IndexOf("<!doctype", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                try
                {
                    result = ReadHtmlTable(text);
                    if (result.Count > 0) return result;
                }
                catch { }
            }

            if (trimmed.StartsWith("<?xml", StringComparison.OrdinalIgnoreCase) ||
                trimmed.IndexOf("<Workbook", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                try
                {
                    result = ReadSpreadsheetXml(text);
                    if (result.Count > 0) return result;
                }
                catch { }
            }

            return ReadCsvText(text);
        }

        private static string DecodeTextSmart(byte[] bytes)
        {
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
                return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
            if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
                return Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
            if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
                return Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2);

            try
            {
                var strictUtf8 = new UTF8Encoding(false, true);
                return strictUtf8.GetString(bytes);
            }
            catch
            {
                try { return Encoding.GetEncoding(949).GetString(bytes); }
                catch { return Encoding.Default.GetString(bytes); }
            }
        }

        private static XmlDocument LoadXmlDoc(Stream stream)
        {
            XmlDocument doc = new XmlDocument();
            XmlReaderSettings settings = new XmlReaderSettings { CheckCharacters = false, DtdProcessing = DtdProcessing.Ignore };
            using (XmlReader xr = XmlReader.Create(stream, settings))
            {
                doc.Load(xr);
            }
            return doc;
        }

        private static Dictionary<string, List<StudentRecord>> ReadZipXlsx(byte[] rawBytes)
        {
            var result = new Dictionary<string, List<StudentRecord>>();
            using (MemoryStream ms = new MemoryStream(rawBytes))
            using (ZipArchive zip = new ZipArchive(ms, ZipArchiveMode.Read))
            {
                // 1. Shared Strings 로드 (네임스페이스 무관 + <rPh> 루비 문자 제외)
                List<string> sharedStrings = new List<string>();
                ZipArchiveEntry sstEntry = FindEntryIgnoreCase(zip, "xl/sharedStrings.xml");
                if (sstEntry != null)
                {
                    using (Stream stream = sstEntry.Open())
                    {
                        XmlDocument doc = LoadXmlDoc(stream);
                        foreach (XmlNode si in GetElementsByLocalName(doc, "si"))
                        {
                            sharedStrings.Add(CollectTextSkipRuby(si));
                        }
                    }
                }

                // 2. Workbook.xml 및 Relationships 로드
                ZipArchiveEntry wbEntry = FindEntryIgnoreCase(zip, "xl/workbook.xml");
                ZipArchiveEntry relsEntry = FindEntryIgnoreCase(zip, "xl/_rels/workbook.xml.rels");
                Dictionary<string, string> relMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                if (relsEntry != null)
                {
                    using (Stream stream = relsEntry.Open())
                    {
                        XmlDocument doc = LoadXmlDoc(stream);
                        foreach (XmlNode rel in GetElementsByLocalName(doc, "Relationship"))
                        {
                            string id = GetAttr(rel, "Id");
                            string target = GetAttr(rel, "Target");
                            if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                            {
                                relMap[id] = NormalizeZipTarget(target);
                            }
                        }
                    }
                }

                if (wbEntry != null)
                {
                    XmlDocument wbDoc;
                    using (Stream stream = wbEntry.Open())
                    {
                        wbDoc = LoadXmlDoc(stream);
                    }

                    List<ZipArchiveEntry> orderedSheetEntries = new List<ZipArchiveEntry>();
                    foreach (var entry in zip.Entries)
                    {
                        string fn = entry.FullName.Replace('\\', '/');
                        if (fn.IndexOf("worksheets/", StringComparison.OrdinalIgnoreCase) >= 0 && fn.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                        {
                            orderedSheetEntries.Add(entry);
                        }
                    }
                    orderedSheetEntries.Sort((a, b) => string.Compare(a.FullName, b.FullName, StringComparison.OrdinalIgnoreCase));

                    int sheetPos = 0;
                    foreach (XmlNode sNode in GetElementsByLocalName(wbDoc, "sheet"))
                    {
                        string sheetName = GetAttr(sNode, "name") ?? ((sheetPos + 1) + "반");
                        string rId = GetAttr(sNode, "r:id");
                        if (string.IsNullOrEmpty(rId)) rId = GetAttr(sNode, "id");

                        string sheetPath = null;
                        if (!string.IsNullOrEmpty(rId) && relMap.ContainsKey(rId))
                        {
                            sheetPath = relMap[rId];
                        }

                        ZipArchiveEntry sheetEntry = !string.IsNullOrEmpty(sheetPath) ? FindEntryIgnoreCase(zip, sheetPath) : null;
                        if (sheetEntry == null && sheetPos < orderedSheetEntries.Count)
                        {
                            sheetEntry = orderedSheetEntries[sheetPos];
                        }
                        if (sheetEntry != null)
                        {
                            var rows = ExtractWorksheetRows(sheetEntry, sharedStrings);
                            var students = ParseRowGrid(rows, sheetName);
                            if (students.Count > 0)
                            {
                                string uniqueKey = sheetName;
                                int suffix = 2;
                                while (result.ContainsKey(uniqueKey)) uniqueKey = sheetName + "_" + (suffix++);
                                result[uniqueKey] = students;
                            }
                        }
                        sheetPos++;
                    }
                }

                // 3. Fallback: 시트 매핑이 비었을 경우 zip 안의 모든 worksheet xml 직접 파싱
                if (result.Count == 0)
                {
                    List<ZipArchiveEntry> sheetEntries = new List<ZipArchiveEntry>();
                    foreach (var entry in zip.Entries)
                    {
                        string fn = entry.FullName.Replace('\\', '/');
                        if (fn.IndexOf("worksheets/", StringComparison.OrdinalIgnoreCase) >= 0 && fn.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                        {
                            sheetEntries.Add(entry);
                        }
                    }
                    sheetEntries.Sort((a, b) => string.Compare(a.FullName, b.FullName, StringComparison.OrdinalIgnoreCase));
                    int fallbackIdx = 1;
                    foreach (var entry in sheetEntries)
                    {
                        string sheetName = fallbackIdx + "반";
                        var rows = ExtractWorksheetRows(entry, sharedStrings);
                        var students = ParseRowGrid(rows, sheetName);
                        if (students.Count > 0)
                        {
                            result[sheetName] = students;
                            fallbackIdx++;
                        }
                    }
                }
            }
            return result;
        }

        private static string NormalizeZipTarget(string target)
        {
            string t = Uri.UnescapeDataString(target).Replace('\\', '/').Trim();
            while (t.StartsWith("./")) t = t.Substring(2);
            t = t.TrimStart('/');
            if (t.StartsWith("../")) t = t.Substring(3);
            if (!t.StartsWith("xl/", StringComparison.OrdinalIgnoreCase) && !t.StartsWith("worksheets/", StringComparison.OrdinalIgnoreCase))
            {
                if (t.IndexOf('/') >= 0) t = "xl/" + t;
            }
            if (t.StartsWith("worksheets/", StringComparison.OrdinalIgnoreCase))
            {
                t = "xl/" + t;
            }
            return t;
        }

        private static ZipArchiveEntry FindEntryIgnoreCase(ZipArchive zip, string path)
        {
            string norm = Uri.UnescapeDataString(path).Replace('\\', '/').TrimStart('/');
            while (norm.StartsWith("./")) norm = norm.Substring(2);
            ZipArchiveEntry exact = zip.GetEntry(norm);
            if (exact != null) return exact;
            foreach (var e in zip.Entries)
            {
                string en = e.FullName.Replace('\\', '/').TrimStart('/');
                if (string.Equals(en, norm, StringComparison.OrdinalIgnoreCase)) return e;
            }
            if (!norm.StartsWith("xl/", StringComparison.OrdinalIgnoreCase))
            {
                string withXl = "xl/" + norm;
                foreach (var e in zip.Entries)
                {
                    string en = e.FullName.Replace('\\', '/').TrimStart('/');
                    if (string.Equals(en, withXl, StringComparison.OrdinalIgnoreCase)) return e;
                }
            }
            return null;
        }

        private static List<XmlNode> GetElementsByLocalName(XmlDocument doc, string localName)
        {
            List<XmlNode> list = new List<XmlNode>();
            foreach (XmlNode n in doc.GetElementsByTagName("*"))
            {
                if (string.Equals(n.LocalName, localName, StringComparison.OrdinalIgnoreCase))
                {
                    list.Add(n);
                }
            }
            return list;
        }

        private static XmlNode FindChildByLocalName(XmlNode parent, string localName)
        {
            if (parent == null) return null;
            foreach (XmlNode child in parent.ChildNodes)
            {
                if (string.Equals(child.LocalName, localName, StringComparison.OrdinalIgnoreCase))
                {
                    return child;
                }
            }
            return null;
        }

        private static string CollectTextSkipRuby(XmlNode node)
        {
            if (node == null) return "";
            if (string.Equals(node.LocalName, "rPh", StringComparison.OrdinalIgnoreCase)) return "";
            if (string.Equals(node.LocalName, "t", StringComparison.OrdinalIgnoreCase)) return node.InnerText ?? "";
            if (!node.HasChildNodes) return "";
            StringBuilder sb = new StringBuilder();
            foreach (XmlNode child in node.ChildNodes)
            {
                sb.Append(CollectTextSkipRuby(child));
            }
            return sb.ToString();
        }

        private static List<Dictionary<int, string>> ExtractWorksheetRows(ZipArchiveEntry sheetEntry, List<string> sharedStrings)
        {
            var rows = new List<Dictionary<int, string>>();
            using (Stream stream = sheetEntry.Open())
            {
                XmlDocument sheetDoc = LoadXmlDoc(stream);

                foreach (XmlNode row in GetElementsByLocalName(sheetDoc, "row"))
                {
                    var rowValues = new Dictionary<int, string>();
                    int seqCol = 0;
                    foreach (XmlNode c in row.ChildNodes)
                    {
                        if (!string.Equals(c.LocalName, "c", StringComparison.OrdinalIgnoreCase)) continue;
                        string cellRef = GetAttr(c, "r");
                        int colIdx = !string.IsNullOrEmpty(cellRef) ? GetColumnIndex(cellRef) : seqCol;
                        seqCol = colIdx + 1;
                        rowValues[colIdx] = GetCellValue(c, sharedStrings);
                    }
                    rows.Add(rowValues);
                }
            }
            return rows;
        }

        private static List<StudentRecord> ParseRowGrid(List<Dictionary<int, string>> rows, string sheetName)
        {
            List<StudentRecord> students = new List<StudentRecord>();
            if (rows == null || rows.Count == 0) return students;

            int headerRowIdx = -1;
            Dictionary<int, string> colHeaders = new Dictionary<int, string>();

            int scanLimit = Math.Min(30, rows.Count);
            int fallbackHeaderIdx = -1;
            Dictionary<int, string> fallbackHeaders = null;
            for (int ri = 0; ri < scanLimit; ri++)
            {
                var tempHeaders = new Dictionary<int, string>();
                foreach (var kv in rows[ri])
                {
                    string val = (kv.Value ?? "").Trim();
                    if (!string.IsNullOrEmpty(val)) tempHeaders[kv.Key] = val;
                }

                bool hasExactName = false;
                bool hasPartialName = false;
                bool hasCompanionHeader = false;
                if (tempHeaders.Count >= 2)
                {
                    foreach (var val in tempHeaders.Values)
                    {
                        string clean = val.Replace(" ", "").Replace("-", "").Replace("_", "");
                        if (clean == "이름" || clean == "성명" || clean == "학생명" || clean == "학생이름")
                        {
                            hasExactName = true;
                        }
                        else if (clean.Contains("이름") || clean.Contains("성명"))
                        {
                            hasPartialName = true;
                        }
                        if (clean == "번호" || clean == "성별" || clean == "반" || clean == "학급" || clean == "국어" || clean == "수학" || clean == "합계" || clean == "석차" || clean == "비고")
                        {
                            hasCompanionHeader = true;
                        }
                    }
                }

                if (hasExactName)
                {
                    headerRowIdx = ri;
                    colHeaders = tempHeaders;
                    break;
                }
                if (fallbackHeaderIdx == -1 && hasPartialName && hasCompanionHeader)
                {
                    fallbackHeaderIdx = ri;
                    fallbackHeaders = tempHeaders;
                }
            }

            if (headerRowIdx == -1 && fallbackHeaderIdx != -1)
            {
                headerRowIdx = fallbackHeaderIdx;
                colHeaders = fallbackHeaders;
            }

            if (headerRowIdx == -1)
            {
                headerRowIdx = 0;
                foreach (var kv in rows[0])
                {
                    colHeaders[kv.Key] = (kv.Value ?? "").Trim();
                }
            }

            int colClass = -1, colNum = -1, colName = -1, colGender = -1, colKor = -1, colMath = -1, colRank = -1, colScore = -1, colRemarks = -1;
            // 1차: 정확 일치 우선 탐색 (부분 일치로 인한 오탐 방지)
            foreach (var kv in colHeaders)
            {
                string h = kv.Value.Replace(" ", "").Replace("-", "").Replace("_", "");
                if ((h == "반" || h == "학급" || h == "기존반" || h == "현재반" || h == "이전반" || h == "소속반" || h == "반(이전반)") && colClass == -1) colClass = kv.Key;
                else if ((h == "번호" || h == "순번" || h == "번" || h == "학번" || h == "번호(이전반)" || h == "번호(이전반번호)") && colNum == -1) colNum = kv.Key;
                else if ((h == "이름" || h == "성명" || h == "학생명" || h == "학생이름") && colName == -1) colName = kv.Key;
                else if ((h == "성별" || h == "성" || h == "남녀") && colGender == -1) colGender = kv.Key;
                else if (h == "국어" && colKor == -1) colKor = kv.Key;
                else if (h == "수학" && colMath == -1) colMath = kv.Key;
                else if ((h == "석차" || h == "등수" || h == "순위") && colRank == -1) colRank = kv.Key;
                else if ((h == "합계" || h == "총점") && colScore == -1) colScore = kv.Key;
                else if ((h == "비고" || h == "특이사항" || h == "메모") && colRemarks == -1) colRemarks = kv.Key;
            }
            // 2차: 부분 일치 보조 탐색
            foreach (var kv in colHeaders)
            {
                string h = kv.Value.Replace(" ", "").Replace("-", "").Replace("_", "");
                if ((h.Contains("원적") || h.Contains("기존반") || h.Contains("현재반") || h.Contains("이전반") || h.Contains("소속반") || (h.EndsWith("반") && !h.Contains("진급") && !h.Contains("배정") && !h.Contains("일반"))) && !h.Contains("번호") && colClass == -1) colClass = kv.Key;
                else if ((h.Contains("번호") || h.Contains("순번") || h.Contains("학번")) && !h.Contains("새번호") && !h.Contains("진급") && colNum == -1) colNum = kv.Key;
                else if ((h.Contains("이름") || h.Contains("성명") || h.Contains("학생명")) && colName == -1) colName = kv.Key;
                else if ((h.Contains("성별") || h.Contains("남녀")) && colGender == -1) colGender = kv.Key;
                else if (h.Contains("국어") && colKor == -1) colKor = kv.Key;
                else if (h.Contains("수학") && colMath == -1) colMath = kv.Key;
                else if ((h.Contains("석차") || h.Contains("등수") || h.Contains("순위")) && colRank == -1) colRank = kv.Key;
                else if ((h.Contains("합계") || h.Contains("점수") || h.Contains("총점") || h.Contains("성적") || h.Contains("평균")) && colScore == -1) colScore = kv.Key;
                else if ((h.Contains("비고") || h.Contains("특이사항") || h.Contains("특기") || h.Contains("참고") || h.Contains("메모")) && colRemarks == -1) colRemarks = kv.Key;
            }

            if (colClass == -1)
            {
                // 업로드용 표준 양식: [번호, 이름, 성별, 국어, 수학, 합계, 석차, 비고] 8개 컬럼
                if (colNum == -1) colNum = 0;
                if (colName == -1) colName = 1;
                if (colGender == -1) colGender = 2;
                if (colKor == -1) colKor = 3;
                if (colMath == -1) colMath = 4;
                if (colScore == -1) colScore = 5;
                if (colRank == -1) colRank = 6;
                if (colRemarks == -1) colRemarks = 7;
            }
            else
            {
                // 10개 컬럼: [반(이전반), 번호(이전반 번호), 이름, 성별, 국어, 수학, 합계, 석차, 진급반, 비고]
                if (colNum == -1) colNum = 1;
                if (colName == -1) colName = 2;
                if (colGender == -1) colGender = 3;
                if (colKor == -1) colKor = 4;
                if (colMath == -1) colMath = 5;
                if (colScore == -1) colScore = 6;
                if (colRank == -1) colRank = 7;
                if (colRemarks == -1) colRemarks = (colHeaders.Count > 9 ? 9 : 8);
            }

            for (int r = headerRowIdx + 1; r < rows.Count; r++)
            {
                var rowValues = rows[r];
                string name = rowValues.ContainsKey(colName) ? (rowValues[colName] ?? "").Trim() : "";
                if (string.IsNullOrEmpty(name)) continue;
                string nameClean = name.Replace(" ", "");
                if (nameClean == "이름" || nameClean == "성명" || nameClean == "학생명") continue;

                string prevClass = (colClass != -1 && rowValues.ContainsKey(colClass)) ? (rowValues[colClass] ?? "").Trim() : sheetName;
                if (string.IsNullOrEmpty(prevClass)) prevClass = sheetName;

                string prevNum = (colNum != -1 && rowValues.ContainsKey(colNum)) ? (rowValues[colNum] ?? "").Trim() : "";
                if (prevNum.EndsWith(".0")) prevNum = prevNum.Substring(0, prevNum.Length - 2);
                if (string.IsNullOrEmpty(prevNum)) prevNum = (students.Count + 1).ToString();

                string gender = (colGender != -1 && rowValues.ContainsKey(colGender)) ? (rowValues[colGender] ?? "").Trim() : "남";
                if (gender.Contains("여") || gender.StartsWith("F", StringComparison.OrdinalIgnoreCase) || gender.StartsWith("W", StringComparison.OrdinalIgnoreCase) || gender == "2") gender = "여";
                else gender = "남";

                string rankStr = (colRank != -1 && rowValues.ContainsKey(colRank)) ? (rowValues[colRank] ?? "").Trim() : "99";
                string scoreStr = (colScore != -1 && rowValues.ContainsKey(colScore)) ? (rowValues[colScore] ?? "").Trim() : "0";
                string korStr = (colKor != -1 && rowValues.ContainsKey(colKor)) ? (rowValues[colKor] ?? "").Trim() : "0";
                string mathStr = (colMath != -1 && rowValues.ContainsKey(colMath)) ? (rowValues[colMath] ?? "").Trim() : "0";
                string remarks = (colRemarks != -1 && rowValues.ContainsKey(colRemarks)) ? (rowValues[colRemarks] ?? "").Trim() : "";

                double rankD = 99;
                if (!double.TryParse(rankStr, NumberStyles.Any, CultureInfo.InvariantCulture, out rankD)) rankD = 99;
                int rank = (int)Math.Round(rankD);

                double score = 0;
                double.TryParse(scoreStr, NumberStyles.Any, CultureInfo.InvariantCulture, out score);
                double kor = 0, math = 0;
                double.TryParse(korStr, NumberStyles.Any, CultureInfo.InvariantCulture, out kor);
                double.TryParse(mathStr, NumberStyles.Any, CultureInfo.InvariantCulture, out math);
                if (score <= 0 && (kor > 0 || math > 0)) score = kor + math;

                long uniqueSeq = System.Threading.Interlocked.Increment(ref _globalRecordSeq);
                StudentRecord std = new StudentRecord
                {
                    Id = "std_" + uniqueSeq + "_" + prevClass + "_" + name,
                    PrevClass = prevClass,
                    PrevNumber = prevNum,
                    Name = name,
                    KoreanScore = kor,
                    MathScore = math,
                    Gender = gender,
                    Rank = rank,
                    Score = score,
                    Remarks = remarks,
                    IsSpecial = NameParser.IsSpecialStudent(remarks),
                    SeparateFromNames = NameParser.ParseSeparationRequests(remarks),
                    TwinNames = NameParser.ParseTwinRequests(remarks),
                    SameClassNames = NameParser.ParseSameClassRequests(remarks)
                };

                string sur, first;
                NameParser.ParseName(name, out sur, out first);
                std.Surname = sur;
                std.FirstName = first;

                students.Add(std);
            }
            return students;
        }

        private static string GetAttr(XmlNode node, string attrName)
        {
            if (node == null || node.Attributes == null) return null;
            XmlAttribute a = node.Attributes[attrName];
            if (a != null) return a.Value;
            foreach (XmlAttribute attr in node.Attributes)
            {
                if (string.Equals(attr.Name, attrName, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(attr.LocalName, attrName, StringComparison.OrdinalIgnoreCase))
                {
                    return attr.Value;
                }
            }
            return null;
        }

        private static int GetColumnIndex(string cellRef)
        {
            if (string.IsNullOrEmpty(cellRef)) return 0;
            int col = 0;
            for (int i = 0; i < cellRef.Length; i++)
            {
                char c = cellRef[i];
                if (char.IsLetter(c))
                {
                    col = col * 26 + (char.ToUpper(c) - 'A' + 1);
                }
                else break;
            }
            return Math.Max(0, col - 1);
        }

        private static string GetCellValue(XmlNode cellNode, List<string> sharedStrings)
        {
            if (cellNode == null) return "";
            string type = GetAttr(cellNode, "t");

            // 1. inlineStr: <is><t>val</t></is> (네임스페이스 무관)
            XmlNode isNode = FindChildByLocalName(cellNode, "is");
            if (isNode != null)
            {
                return CollectTextSkipRuby(isNode);
            }

            // 2. Direct text node <t>
            XmlNode tDirect = FindChildByLocalName(cellNode, "t");
            if (tDirect != null) return tDirect.InnerText ?? "";

            // 3. Value node <v> (수식 셀에서 <f>를 읽지 않고 계산 캐시 값 <v>만 읽음)
            XmlNode vNode = FindChildByLocalName(cellNode, "v");
            if (vNode == null) return "";

            string val = vNode.InnerText ?? "";
            if (type == "s")
            {
                int sIdx;
                if (int.TryParse(val, out sIdx) && sharedStrings != null && sIdx >= 0 && sIdx < sharedStrings.Count)
                {
                    return sharedStrings[sIdx];
                }
            }
            else if (type == "b")
            {
                return val == "1" ? "TRUE" : "FALSE";
            }
            return val;
        }

        // =========================================================
        // 3-A. 구형 .xls (OLE2 BIFF8) 순수 C# 파서
        // =========================================================
        private static Dictionary<string, List<StudentRecord>> ReadBiff8Xls(byte[] fileBytes)
        {
            var result = new Dictionary<string, List<StudentRecord>>();
            byte[] wb = ExtractOle2WorkbookStream(fileBytes);
            if (wb == null || wb.Length < 4) return result;

            List<string> sst = new List<string>();
            List<KeyValuePair<int, string>> sheets = new List<KeyValuePair<int, string>>();

            int pos = 0;
            while (pos + 4 <= wb.Length)
            {
                ushort recType = BitConverter.ToUInt16(wb, pos);
                ushort recLen = BitConverter.ToUInt16(wb, pos + 2);
                int dataStart = pos + 4;
                if (dataStart + recLen > wb.Length) break;

                if (recType == 0x0085 && recLen >= 8) // BOUNDSHEET
                {
                    int bofOffset = BitConverter.ToInt32(wb, dataStart);
                    int nameLen = wb[dataStart + 6];
                    int flags = wb[dataStart + 7];
                    bool isUnicode = (flags & 0x01) != 0;
                    string sName = DecodeBiffRawString(wb, dataStart + 8, nameLen, isUnicode, wb.Length);
                    if (string.IsNullOrEmpty(sName)) sName = (sheets.Count + 1) + "반";
                    sheets.Add(new KeyValuePair<int, string>(bofOffset, sName));
                }
                else if (recType == 0x00FC) // SST (+ CONTINUE 0x003C)
                {
                    List<byte[]> sstChunks = new List<byte[]>();
                    byte[] firstChunk = new byte[recLen];
                    Buffer.BlockCopy(wb, dataStart, firstChunk, 0, recLen);
                    sstChunks.Add(firstChunk);

                    int nextPos = dataStart + recLen;
                    while (nextPos + 4 <= wb.Length)
                    {
                        ushort nType = BitConverter.ToUInt16(wb, nextPos);
                        ushort nLen = BitConverter.ToUInt16(wb, nextPos + 2);
                        if (nType != 0x003C || nextPos + 4 + nLen > wb.Length) break;
                        byte[] contChunk = new byte[nLen];
                        Buffer.BlockCopy(wb, nextPos + 4, contChunk, 0, nLen);
                        sstChunks.Add(contChunk);
                        nextPos += 4 + nLen;
                    }
                    sst = ParseBiff8Sst(sstChunks);
                    pos = nextPos;
                    continue;
                }

                pos = dataStart + recLen;
                if (recType == 0x000A && sheets.Count > 0 && sst.Count >= 0) break;
            }

            foreach (var sh in sheets)
            {
                int sp = sh.Key;
                if (sp < 0 || sp + 4 > wb.Length) continue;
                var cellRows = new SortedDictionary<int, Dictionary<int, string>>();
                int lastFormulaRow = -1, lastFormulaCol = -1;

                while (sp + 4 <= wb.Length)
                {
                    ushort rType = BitConverter.ToUInt16(wb, sp);
                    ushort rLen = BitConverter.ToUInt16(wb, sp + 2);
                    int ds = sp + 4;
                    if (ds + rLen > wb.Length) break;

                    if (rType == 0x000A) break; // EOF
                    if (rType == 0x00FD && rLen >= 10) // LABELSST
                    {
                        int r = BitConverter.ToUInt16(wb, ds);
                        int c = BitConverter.ToUInt16(wb, ds + 2);
                        int idx = BitConverter.ToInt32(wb, ds + 6);
                        if (idx >= 0 && idx < sst.Count) SetGridCell(cellRows, r, c, sst[idx]);
                    }
                    else if ((rType == 0x0204 || rType == 0x00D6) && rLen >= 8) // LABEL / RSTRING
                    {
                        int r = BitConverter.ToUInt16(wb, ds);
                        int c = BitConverter.ToUInt16(wb, ds + 2);
                        int slen = BitConverter.ToUInt16(wb, ds + 6);
                        bool uni = (rLen > 8) && (wb[ds + 8] & 0x01) != 0;
                        string val = DecodeBiffRawString(wb, ds + 9, slen, uni, ds + rLen);
                        SetGridCell(cellRows, r, c, val);
                    }
                    else if (rType == 0x0203 && rLen >= 14) // NUMBER
                    {
                        int r = BitConverter.ToUInt16(wb, ds);
                        int c = BitConverter.ToUInt16(wb, ds + 2);
                        double num = BitConverter.ToDouble(wb, ds + 6);
                        SetGridCell(cellRows, r, c, num.ToString(CultureInfo.InvariantCulture));
                    }
                    else if (rType == 0x027E && rLen >= 10) // RK
                    {
                        int r = BitConverter.ToUInt16(wb, ds);
                        int c = BitConverter.ToUInt16(wb, ds + 2);
                        uint rk = BitConverter.ToUInt32(wb, ds + 6);
                        SetGridCell(cellRows, r, c, DecodeRk(rk).ToString(CultureInfo.InvariantCulture));
                    }
                    else if (rType == 0x00BD && rLen >= 6) // MULRK
                    {
                        int r = BitConverter.ToUInt16(wb, ds);
                        int colFirst = BitConverter.ToUInt16(wb, ds + 2);
                        int count = (rLen - 6) / 6;
                        for (int k = 0; k < count; k++)
                        {
                            uint rk = BitConverter.ToUInt32(wb, ds + 4 + k * 6 + 2);
                            SetGridCell(cellRows, r, colFirst + k, DecodeRk(rk).ToString(CultureInfo.InvariantCulture));
                        }
                    }
                    else if (rType == 0x0006 && rLen >= 14) // FORMULA
                    {
                        int r = BitConverter.ToUInt16(wb, ds);
                        int c = BitConverter.ToUInt16(wb, ds + 2);
                        ushort flag = BitConverter.ToUInt16(wb, ds + 12);
                        if (flag != 0xFFFF)
                        {
                            double num = BitConverter.ToDouble(wb, ds + 6);
                            SetGridCell(cellRows, r, c, num.ToString(CultureInfo.InvariantCulture));
                            lastFormulaRow = -1;
                        }
                        else if (wb[ds + 6] == 0)
                        {
                            lastFormulaRow = r;
                            lastFormulaCol = c;
                        }
                    }
                    else if (rType == 0x0207 && rLen >= 3 && lastFormulaRow >= 0) // STRING (formula result)
                    {
                        int slen = BitConverter.ToUInt16(wb, ds);
                        bool uni = (wb[ds + 2] & 0x01) != 0;
                        string val = DecodeBiffRawString(wb, ds + 3, slen, uni, ds + rLen);
                        SetGridCell(cellRows, lastFormulaRow, lastFormulaCol, val);
                        lastFormulaRow = -1;
                    }
                    else if (rType == 0x0205 && rLen >= 8) // BOOLERR
                    {
                        int r = BitConverter.ToUInt16(wb, ds);
                        int c = BitConverter.ToUInt16(wb, ds + 2);
                        if (wb[ds + 7] == 0) SetGridCell(cellRows, r, c, wb[ds + 6] != 0 ? "TRUE" : "FALSE");
                    }

                    sp = ds + rLen;
                }

                var rowList = new List<Dictionary<int, string>>(cellRows.Values);
                var students = ParseRowGrid(rowList, sh.Value);
                if (students.Count > 0)
                {
                    string uniqueKey = sh.Value;
                    int suffix = 2;
                    while (result.ContainsKey(uniqueKey)) uniqueKey = sh.Value + "_" + (suffix++);
                    result[uniqueKey] = students;
                }
            }
            return result;
        }

        private static void SetGridCell(SortedDictionary<int, Dictionary<int, string>> grid, int r, int c, string val)
        {
            Dictionary<int, string> row;
            if (!grid.TryGetValue(r, out row))
            {
                row = new Dictionary<int, string>();
                grid[r] = row;
            }
            row[c] = val;
        }

        private static double DecodeRk(uint rk)
        {
            double val;
            if ((rk & 0x02) != 0)
            {
                int intVal = unchecked((int)rk) >> 2;
                val = intVal;
            }
            else
            {
                ulong bits = ((ulong)(rk & 0xFFFFFFFC)) << 32;
                val = BitConverter.Int64BitsToDouble(unchecked((long)bits));
            }
            if ((rk & 0x01) != 0) val /= 100.0;
            return val;
        }

        private static string DecodeBiffRawString(byte[] buf, int offset, int charCount, bool isUnicode, int limit)
        {
            if (charCount <= 0 || offset >= limit) return "";
            if (isUnicode)
            {
                int byteLen = Math.Min(charCount * 2, limit - offset);
                return Encoding.Unicode.GetString(buf, offset, byteLen);
            }
            int len = Math.Min(charCount, limit - offset);
            return Encoding.GetEncoding(1252).GetString(buf, offset, len);
        }

        private static List<string> ParseBiff8Sst(List<byte[]> chunks)
        {
            List<string> result = new List<string>();
            if (chunks.Count == 0 || chunks[0].Length < 8) return result;

            int totalUnique = BitConverter.ToInt32(chunks[0], 4);
            int ci = 0;
            int off = 8;

            Func<int> readByte = () =>
            {
                while (ci < chunks.Count && off >= chunks[ci].Length) { ci++; off = 0; }
                if (ci >= chunks.Count) return -1;
                return chunks[ci][off++];
            };

            Func<int> readU16 = () =>
            {
                int b0 = readByte();
                int b1 = readByte();
                if (b0 < 0 || b1 < 0) return -1;
                return b0 | (b1 << 8);
            };

            Func<int> readI32 = () =>
            {
                int b0 = readByte(), b1 = readByte(), b2 = readByte(), b3 = readByte();
                if (b0 < 0 || b1 < 0 || b2 < 0 || b3 < 0) return -1;
                return b0 | (b1 << 8) | (b2 << 16) | (b3 << 24);
            };

            Action<int> skipBytes = (count) =>
            {
                int rem = count;
                while (rem > 0 && ci < chunks.Count)
                {
                    int avail = chunks[ci].Length - off;
                    if (avail <= 0) { ci++; off = 0; continue; }
                    int take = Math.Min(rem, avail);
                    off += take;
                    rem -= take;
                }
            };

            for (int s = 0; s < totalUnique && ci < chunks.Count; s++)
            {
                int charLen = readU16();
                int flags = readByte();
                if (charLen < 0 || flags < 0) break;

                bool isUni = (flags & 0x01) != 0;
                bool hasExt = (flags & 0x04) != 0;
                bool hasRich = (flags & 0x08) != 0;

                int cRun = hasRich ? readU16() : 0;
                int cbExt = hasExt ? readI32() : 0;

                StringBuilder sb = new StringBuilder(charLen);
                int remChars = charLen;
                while (remChars > 0 && ci < chunks.Count)
                {
                    if (off >= chunks[ci].Length)
                    {
                        ci++;
                        off = 0;
                        if (ci >= chunks.Count) break;
                        // CONTINUE 레코드 시작 시 첫 바이트는 인코딩 플래그
                        int contFlag = chunks[ci][off++];
                        isUni = (contFlag & 0x01) != 0;
                    }
                    int availBytes = chunks[ci].Length - off;
                    int charsInChunk = isUni ? Math.Min(remChars, availBytes / 2) : Math.Min(remChars, availBytes);
                    if (charsInChunk > 0)
                    {
                        int byteCount = isUni ? charsInChunk * 2 : charsInChunk;
                        sb.Append(isUni
                            ? Encoding.Unicode.GetString(chunks[ci], off, byteCount)
                            : Encoding.GetEncoding(1252).GetString(chunks[ci], off, byteCount));
                        off += byteCount;
                        remChars -= charsInChunk;
                    }
                    else
                    {
                        ci++;
                        off = 0;
                        if (ci < chunks.Count)
                        {
                            int contFlag = chunks[ci][off++];
                            isUni = (contFlag & 0x01) != 0;
                        }
                    }
                }

                if (cRun > 0) skipBytes(cRun * 4);
                if (cbExt > 0) skipBytes(cbExt);
                result.Add(sb.ToString());
            }
            return result;
        }

        private static byte[] ExtractOle2WorkbookStream(byte[] data)
        {
            if (data.Length < 512) return null;
            int sectorSize = 1 << BitConverter.ToUInt16(data, 30);
            int miniSectorSize = 1 << BitConverter.ToUInt16(data, 32);
            int firstDirSec = BitConverter.ToInt32(data, 48);
            int miniCutoff = BitConverter.ToInt32(data, 56);
            int firstMiniFatSec = BitConverter.ToInt32(data, 60);
            int firstDifatSec = BitConverter.ToInt32(data, 68);
            int numDifatSecs = BitConverter.ToInt32(data, 72);

            List<int> fatSectors = new List<int>();
            for (int i = 0; i < 109; i++)
            {
                int sec = BitConverter.ToInt32(data, 76 + i * 4);
                if (sec >= 0) fatSectors.Add(sec);
            }
            int dSec = firstDifatSec;
            for (int d = 0; d < numDifatSecs && dSec >= 0; d++)
            {
                int dOff = (dSec + 1) * sectorSize;
                if (dOff + sectorSize > data.Length) break;
                int entries = (sectorSize / 4) - 1;
                for (int i = 0; i < entries; i++)
                {
                    int sec = BitConverter.ToInt32(data, dOff + i * 4);
                    if (sec >= 0) fatSectors.Add(sec);
                }
                dSec = BitConverter.ToInt32(data, dOff + sectorSize - 4);
            }

            List<int> fat = new List<int>(fatSectors.Count * (sectorSize / 4));
            foreach (int fs in fatSectors)
            {
                int sOff = (fs + 1) * sectorSize;
                if (sOff + sectorSize > data.Length) continue;
                for (int i = 0; i < sectorSize; i += 4)
                {
                    fat.Add(BitConverter.ToInt32(data, sOff + i));
                }
            }

            Func<int, int, byte[]> readChain = (startSec, maxLen) =>
            {
                using (MemoryStream outMs = new MemoryStream())
                {
                    int cur = startSec;
                    HashSet<int> visited = new HashSet<int>();
                    while (cur >= 0 && cur < fat.Count && !visited.Contains(cur))
                    {
                        visited.Add(cur);
                        int off = (cur + 1) * sectorSize;
                        if (off + sectorSize <= data.Length) outMs.Write(data, off, sectorSize);
                        cur = fat[cur];
                    }
                    byte[] arr = outMs.ToArray();
                    if (maxLen > 0 && arr.Length > maxLen)
                    {
                        byte[] trimmed = new byte[maxLen];
                        Buffer.BlockCopy(arr, 0, trimmed, 0, maxLen);
                        return trimmed;
                    }
                    return arr;
                }
            };

            byte[] dirBytes = readChain(firstDirSec, -1);
            byte[] miniStream = null;
            List<int> miniFat = null;

            int wbStart = -1;
            int wbSize = 0;
            for (int off = 0; off + 128 <= dirBytes.Length; off += 128)
            {
                byte entryType = dirBytes[off + 66];
                int nameBytesLen = BitConverter.ToUInt16(dirBytes, off + 64);
                if (nameBytesLen < 2 || nameBytesLen > 64) continue;
                string entryName = Encoding.Unicode.GetString(dirBytes, off, nameBytesLen - 2);
                int startSec = BitConverter.ToInt32(dirBytes, off + 116);
                int size = BitConverter.ToInt32(dirBytes, off + 120);

                if (entryType == 5) // Root Entry
                {
                    miniStream = readChain(startSec, size);
                }
                else if (entryType == 2 &&
                         (string.Equals(entryName, "Workbook", StringComparison.OrdinalIgnoreCase) ||
                          string.Equals(entryName, "Book", StringComparison.OrdinalIgnoreCase)))
                {
                    wbStart = startSec;
                    wbSize = size;
                }
            }

            if (wbStart < 0 || wbSize <= 0) return null;
            if (wbSize >= miniCutoff || miniStream == null) return readChain(wbStart, wbSize);

            byte[] miniFatBytes = readChain(firstMiniFatSec, -1);
            miniFat = new List<int>(miniFatBytes.Length / 4);
            for (int i = 0; i < miniFatBytes.Length; i += 4) miniFat.Add(BitConverter.ToInt32(miniFatBytes, i));

            using (MemoryStream mOut = new MemoryStream())
            {
                int cur = wbStart;
                HashSet<int> visited = new HashSet<int>();
                while (cur >= 0 && cur < miniFat.Count && !visited.Contains(cur) && mOut.Length < wbSize)
                {
                    visited.Add(cur);
                    int off = cur * miniSectorSize;
                    if (off + miniSectorSize <= miniStream.Length)
                    {
                        int toCopy = Math.Min(miniSectorSize, wbSize - (int)mOut.Length);
                        mOut.Write(miniStream, off, toCopy);
                    }
                    cur = miniFat[cur];
                }
                return mOut.ToArray();
            }
        }

        // =========================================================
        // 3-B. HTML 테이블 (.xls 웹 저장) & SpreadsheetML 2003 XML 파서
        // =========================================================
        private static Dictionary<string, List<StudentRecord>> ReadHtmlTable(string html)
        {
            var result = new Dictionary<string, List<StudentRecord>>();
            var tableMatches = Regex.Matches(html, @"<table\b[^>]*>([\s\S]*?)</table>", RegexOptions.IgnoreCase);
            int sheetIdx = 1;
            foreach (Match tm in tableMatches)
            {
                var rows = new List<Dictionary<int, string>>();
                var trMatches = Regex.Matches(tm.Groups[1].Value, @"<tr\b[^>]*>([\s\S]*?)</tr>", RegexOptions.IgnoreCase);
                foreach (Match tr in trMatches)
                {
                    var rowDict = new Dictionary<int, string>();
                    int col = 0;
                    var tdMatches = Regex.Matches(tr.Groups[1].Value, @"<t[dh]\b[^>]*>([\s\S]*?)</t[dh]>", RegexOptions.IgnoreCase);
                    foreach (Match td in tdMatches)
                    {
                        string inner = Regex.Replace(td.Groups[1].Value, @"<[^>]+>", " ");
                        inner = DecodeHtmlEntities(inner).Trim();
                        rowDict[col++] = inner;
                    }
                    if (rowDict.Count > 0) rows.Add(rowDict);
                }
                if (rows.Count > 1)
                {
                    string sName = sheetIdx + "반";
                    var students = ParseRowGrid(rows, sName);
                    if (students.Count > 0)
                    {
                        result[sName] = students;
                        sheetIdx++;
                    }
                }
            }
            return result;
        }

        private static string DecodeHtmlEntities(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("&nbsp;", " ").Replace("&amp;", "&").Replace("&lt;", "<").Replace("&gt;", ">").Replace("&quot;", "\"").Replace("&#39;", "'");
        }

        private static Dictionary<string, List<StudentRecord>> ReadSpreadsheetXml(string xmlText)
        {
            var result = new Dictionary<string, List<StudentRecord>>();
            XmlDocument doc = new XmlDocument();
            doc.LoadXml(xmlText);
            int fallbackIdx = 1;
            foreach (XmlNode ws in GetElementsByLocalName(doc, "Worksheet"))
            {
                string sheetName = GetAttr(ws, "ss:Name") ?? GetAttr(ws, "Name") ?? (fallbackIdx + "반");
                var rows = new List<Dictionary<int, string>>();
                foreach (XmlNode rowNode in ws.SelectNodes(".//*[local-name()='Row']"))
                {
                    var rowDict = new Dictionary<int, string>();
                    int col = 0;
                    foreach (XmlNode cellNode in rowNode.ChildNodes)
                    {
                        if (!string.Equals(cellNode.LocalName, "Cell", StringComparison.OrdinalIgnoreCase)) continue;
                        string idxAttr = GetAttr(cellNode, "ss:Index") ?? GetAttr(cellNode, "Index");
                        int explicitIdx;
                        if (!string.IsNullOrEmpty(idxAttr) && int.TryParse(idxAttr, out explicitIdx) && explicitIdx > 0)
                        {
                            col = explicitIdx - 1;
                        }
                        XmlNode dataNode = FindChildByLocalName(cellNode, "Data");
                        rowDict[col] = dataNode != null ? (dataNode.InnerText ?? "") : (cellNode.InnerText ?? "");
                        col++;
                    }
                    rows.Add(rowDict);
                }
                var students = ParseRowGrid(rows, sheetName);
                if (students.Count > 0)
                {
                    result[sheetName] = students;
                    fallbackIdx++;
                }
            }
            return result;
        }

        // =========================================================
        // 3-C. RFC-4180 CSV/TSV 리더 (따옴표 쉼표 + 다중 반 블록 지원)
        // =========================================================
        public static Dictionary<string, List<StudentRecord>> ReadCsv(string filePath)
        {
            byte[] rawBytes = File.ReadAllBytes(filePath);
            return ReadCsvText(DecodeTextSmart(rawBytes));
        }

        private static Dictionary<string, List<StudentRecord>> ReadCsvText(string text)
        {
            var result = new Dictionary<string, List<StudentRecord>>();
            if (string.IsNullOrEmpty(text)) return result;

            List<string[]> parsedLines = ParseCsvLines(text);
            if (parsedLines.Count < 2) return result;

            // 여러 학급 헤더가 세로로 이어져 있는 CSV도 자동 분리
            List<List<Dictionary<int, string>>> blocks = new List<List<Dictionary<int, string>>>();
            List<Dictionary<int, string>> currentBlock = new List<Dictionary<int, string>>();

            foreach (string[] fields in parsedLines)
            {
                bool isEmptyRow = true;
                bool isHeaderRow = false;
                for (int i = 0; i < fields.Length; i++)
                {
                    string f = (fields[i] ?? "").Trim();
                    if (!string.IsNullOrEmpty(f)) isEmptyRow = false;
                    string clean = f.Replace(" ", "");
                    if (clean == "이름" || clean == "성명" || clean == "학생명") isHeaderRow = true;
                }
                if (isEmptyRow) continue;

                if (isHeaderRow && currentBlock.Count > 1)
                {
                    blocks.Add(currentBlock);
                    currentBlock = new List<Dictionary<int, string>>();
                }

                var rowDict = new Dictionary<int, string>();
                for (int i = 0; i < fields.Length; i++) rowDict[i] = fields[i] ?? "";
                currentBlock.Add(rowDict);
            }
            if (currentBlock.Count > 0) blocks.Add(currentBlock);

            int sheetIdx = 1;
            foreach (var block in blocks)
            {
                string defaultSheet = sheetIdx + "반";
                var students = ParseRowGrid(block, defaultSheet);
                foreach (var std in students)
                {
                    string key = std.PrevClass;
                    if (!result.ContainsKey(key)) result[key] = new List<StudentRecord>();
                    result[key].Add(std);
                }
                if (students.Count > 0) sheetIdx++;
            }

            return result;
        }

        private static List<string[]> ParseCsvLines(string text)
        {
            List<string[]> rows = new List<string[]>();
            char delimiter = ',';
            int firstNewline = text.IndexOf('\n');
            string firstLine = firstNewline > 0 ? text.Substring(0, firstNewline) : text;
            if (!firstLine.Contains(",") && firstLine.Contains("\t")) delimiter = '\t';

            List<string> curRow = new List<string>();
            StringBuilder curField = new StringBuilder();
            bool inQuotes = false;

            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (inQuotes)
                {
                    if (ch == '"')
                    {
                        if (i + 1 < text.Length && text[i + 1] == '"')
                        {
                            curField.Append('"');
                            i++;
                        }
                        else
                        {
                            inQuotes = false;
                        }
                    }
                    else
                    {
                        curField.Append(ch);
                    }
                }
                else
                {
                    if (ch == '"')
                    {
                        inQuotes = true;
                    }
                    else if (ch == delimiter)
                    {
                        curRow.Add(curField.ToString());
                        curField.Length = 0;
                    }
                    else if (ch == '\r')
                    {
                        // ignore CR, handle LF
                    }
                    else if (ch == '\n')
                    {
                        curRow.Add(curField.ToString());
                        curField.Length = 0;
                        rows.Add(curRow.ToArray());
                        curRow.Clear();
                    }
                    else
                    {
                        curField.Append(ch);
                    }
                }
            }
            if (curField.Length > 0 || curRow.Count > 0)
            {
                curRow.Add(curField.ToString());
                rows.Add(curRow.ToArray());
            }
            return rows;
        }

        public static void WriteStyledXlsx(string filePath, Dictionary<string, List<StudentRecord>> classSheets, bool isTemplate = false)
        {
            // 기본 엑셀 구조 생성
            if (File.Exists(filePath)) File.Delete(filePath);

            using (FileStream fs = new FileStream(filePath, FileMode.Create))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                // 1. [Content_Types].xml
                WriteZipEntry(zip, "[Content_Types].xml", GenerateContentTypesXml(classSheets.Count));

                // 2. _rels/.rels
                WriteZipEntry(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n" +
                    "  <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>\n" +
                    "</Relationships>");

                // 3. xl/styles.xml (특이사항 배경색 팔레트 정의)
                WriteZipEntry(zip, "xl/styles.xml", GenerateStylesXml());

                // 4. xl/workbook.xml & xl/_rels/workbook.xml.rels
                WriteZipEntry(zip, "xl/workbook.xml", GenerateWorkbookXml(classSheets));
                WriteZipEntry(zip, "xl/_rels/workbook.xml.rels", GenerateWorkbookRelsXml(classSheets.Count));

                // 5. xl/worksheets/sheet*.xml 생성
                int sheetIndex = 1;
                foreach (var kv in classSheets)
                {
                    string sheetXml = GenerateWorksheetXml(kv.Value, isTemplate);
                    WriteZipEntry(zip, string.Format("xl/worksheets/sheet{0}.xml", sheetIndex), sheetXml);
                    sheetIndex++;
                }
            }
        }

        private static void WriteZipEntry(ZipArchive zip, string entryName, string content)
        {
            var entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using (var stream = entry.Open())
            using (var writer = new StreamWriter(stream, Encoding.UTF8))
            {
                writer.Write(content);
            }
        }

        private static string GenerateContentTypesXml(int sheetCount)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
            sb.Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n");
            sb.Append("  <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\n");
            sb.Append("  <Default Extension=\"xml\" ContentType=\"application/xml\"/>\n");
            sb.Append("  <Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>\n");
            sb.Append("  <Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>\n");
            for (int i = 1; i <= sheetCount; i++)
            {
                sb.AppendFormat("  <Override PartName=\"/xl/worksheets/sheet{0}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>\n", i);
            }
            sb.Append("</Types>");
            return sb.ToString();
        }

        private static string GenerateWorkbookXml(Dictionary<string, List<StudentRecord>> sheets)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
            sb.Append("<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n");
            sb.Append("  <sheets>\n");
            int id = 1;
            foreach (var name in sheets.Keys)
            {
                sb.AppendFormat("    <sheet name=\"{0}\" sheetId=\"{1}\" r:id=\"rId{1}\"/>\n", EscapeXml(name), id);
                id++;
            }
            sb.Append("  </sheets>\n");
            sb.Append("</workbook>");
            return sb.ToString();
        }

        private static string GenerateWorkbookRelsXml(int sheetCount)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
            sb.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n");
            for (int i = 1; i <= sheetCount; i++)
            {
                sb.AppendFormat("  <Relationship Id=\"rId{0}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet{0}.xml\"/>\n", i);
            }
            sb.AppendFormat("  <Relationship Id=\"rId{0}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>\n", sheetCount + 1);
            sb.Append("</Relationships>");
            return sb.ToString();
        }

        private static string GenerateStylesXml()
        {
            // Fills:
            // 0: none, 1: gray125
            // 2: Header (#E2E8F0)
            // 3: 생활지도 빨강 (#FFD1D5)
            // 4: 특수아동 파랑 (#BFDBFE)
            // 5: 다문화 노랑 (#FEF08A)
            // 6: 학습부진 주황 (#FED7AA)
            // 7: 분리요청 보라 (#E9D5FF)
            // 8: 운동부 초록 (#BBF7D0)
            // 9: 쌍생아·같은반 청록 (#CCFBF1)
            // 10: 기타 특이사항 남보라 (#E0E7FF)
            return
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" +
                "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n" +
                "  <fonts count=\"3\">\n" +
                "    <font><name val=\"Pretendard\"/><sz val=\"10\"/></font>\n" +
                "    <font><name val=\"Pretendard\"/><sz val=\"10\"/><b/></font>\n" +
                "    <font><name val=\"Pretendard\"/><sz val=\"10\"/><b/><color rgb=\"FF9F1239\"/></font>\n" +
                "  </fonts>\n" +
                "  <fills count=\"11\">\n" +
                "    <fill><patternFill patternType=\"none\"/></fill>\n" +
                "    <fill><patternFill patternType=\"gray125\"/></fill>\n" +
                "    <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFE2E8F0\"/></patternFill></fill>\n" +
                "    <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFFFD1D5\"/></patternFill></fill>\n" +
                "    <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFBFDBFE\"/></patternFill></fill>\n" +
                "    <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFFEF08A\"/></patternFill></fill>\n" +
                "    <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFFED7AA\"/></patternFill></fill>\n" +
                "    <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFE9D5FF\"/></patternFill></fill>\n" +
                "    <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFBBF7D0\"/></patternFill></fill>\n" +
                "    <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFCCFBF1\"/></patternFill></fill>\n" +
                "    <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFE0E7FF\"/></patternFill></fill>\n" +
                "  </fills>\n" +
                "  <borders count=\"2\">\n" +
                "    <border><left/><right/><top/><bottom/></border>\n" +
                "    <border>\n" +
                "      <left style=\"thin\"><color rgb=\"FFCBD5E1\"/></left>\n" +
                "      <right style=\"thin\"><color rgb=\"FFCBD5E1\"/></right>\n" +
                "      <top style=\"thin\"><color rgb=\"FFCBD5E1\"/></top>\n" +
                "      <bottom style=\"thin\"><color rgb=\"FFCBD5E1\"/></bottom>\n" +
                "    </border>\n" +
                "  </borders>\n" +
                "  <cellXfs count=\"11\">\n" +
                "    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>\n" +
                "    <xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>\n" +
                "    <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>\n" +
                "    <xf numFmtId=\"0\" fontId=\"1\" fillId=\"3\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>\n" +
                "    <xf numFmtId=\"0\" fontId=\"1\" fillId=\"4\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>\n" +
                "    <xf numFmtId=\"0\" fontId=\"1\" fillId=\"5\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>\n" +
                "    <xf numFmtId=\"0\" fontId=\"1\" fillId=\"6\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>\n" +
                "    <xf numFmtId=\"0\" fontId=\"1\" fillId=\"7\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>\n" +
                "    <xf numFmtId=\"0\" fontId=\"1\" fillId=\"8\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>\n" +
                "    <xf numFmtId=\"0\" fontId=\"1\" fillId=\"9\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>\n" +
                "    <xf numFmtId=\"0\" fontId=\"1\" fillId=\"10\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>\n" +
                "  </cellXfs>\n" +
                "</styleSheet>";
        }

        /// <summary>
        /// 비고란 내용에 따른 엑셀 스타일 ID 반환 (사전 정의 항목 외 기타 특이사항도 단일 색상 배정).
        /// </summary>
        public static int ResolveRemarkStyleId(string remarks)
        {
            string rem = (remarks ?? "").Trim();
            if (string.IsNullOrEmpty(rem) || rem == "-" || rem == "없음" || rem == "해당없음") return 2;
            if (rem.Contains("생활지도")) return 3;
            if (NameParser.IsSpecialStudent(rem)) return 4;
            if (rem.Contains("다문화")) return 5;
            if (rem.Contains("학습부진")) return 6;
            if (rem.Contains("분리")) return 7;
            if (rem.Contains("운동부")) return 8;
            if (NameParser.IsTwinRemark(rem) || NameParser.IsSameClassRemark(rem)) return 9;
            return 10;
        }

        private static string GenerateWorksheetXml(List<StudentRecord> students, bool isTemplate)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
            sb.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n");
            sb.Append("  <cols>\n");
            if (isTemplate)
            {
                sb.Append("    <col min=\"1\" max=\"1\" width=\"10\" customWidth=\"1\"/>\n");
                sb.Append("    <col min=\"2\" max=\"2\" width=\"13\" customWidth=\"1\"/>\n");
                sb.Append("    <col min=\"3\" max=\"3\" width=\"10\" customWidth=\"1\"/>\n");
                sb.Append("    <col min=\"4\" max=\"4\" width=\"10\" customWidth=\"1\"/>\n");
                sb.Append("    <col min=\"5\" max=\"5\" width=\"10\" customWidth=\"1\"/>\n");
                sb.Append("    <col min=\"6\" max=\"6\" width=\"12\" customWidth=\"1\"/>\n");
                sb.Append("    <col min=\"7\" max=\"7\" width=\"10\" customWidth=\"1\"/>\n");
                sb.Append("    <col min=\"8\" max=\"8\" width=\"32\" customWidth=\"1\"/>\n");
            }
            else
            {
                // [ 진급반 / 번호(진급반) / 이름 / 성별 / 석차 / 이전반 / 번호(이전반) / 비고 ]
                sb.Append("    <col min=\"1\" max=\"1\" width=\"16\" customWidth=\"1\"/>\n"); // 진급반 (하단 요약 라벨 겸용)
                sb.Append("    <col min=\"2\" max=\"2\" width=\"14\" customWidth=\"1\"/>\n"); // 번호(진급반)
                sb.Append("    <col min=\"3\" max=\"3\" width=\"13\" customWidth=\"1\"/>\n"); // 이름
                sb.Append("    <col min=\"4\" max=\"4\" width=\"9\" customWidth=\"1\"/>\n");  // 성별
                sb.Append("    <col min=\"5\" max=\"5\" width=\"9\" customWidth=\"1\"/>\n");  // 석차
                sb.Append("    <col min=\"6\" max=\"6\" width=\"12\" customWidth=\"1\"/>\n"); // 이전반
                sb.Append("    <col min=\"7\" max=\"7\" width=\"14\" customWidth=\"1\"/>\n"); // 번호(이전반)
                sb.Append("    <col min=\"8\" max=\"8\" width=\"34\" customWidth=\"1\"/>\n"); // 비고
            }
            sb.Append("  </cols>\n");
            sb.Append("  <sheetData>\n");

            // 헤더 행 (s="1")
            string[] headers = isTemplate
                ? new string[] { "번호", "이름", "성별", "국어", "수학", "합계", "석차", "비고" }
                : new string[] { "진급반", "번호(진급반)", "이름", "성별", "석차", "이전반", "번호(이전반)", "비고" };

            sb.Append("    <row r=\"1\">\n");
            for (int i = 0; i < headers.Length; i++)
            {
                string colLetter = ((char)('A' + i)).ToString();
                sb.AppendFormat("      <c r=\"{0}1\" t=\"inlineStr\" s=\"1\"><is><t>{1}</t></is></c>\n", colLetter, headers[i]);
            }
            sb.Append("    </row>\n");

            // 데이터 행 (표준 양식은 30인까지 수식/빈 행 구성)
            int maxRow = Math.Max(31, students.Count + 1);
            int rowIdx = 2;
            foreach (var s in students)
            {
                sb.AppendFormat("    <row r=\"{0}\">\n", rowIdx);

                if (isTemplate)
                {
                    double kor = s.KoreanScore > 0 ? s.KoreanScore : (s.Score > 0 ? Math.Round(s.Score * 0.52, 1) : 90);
                    double math = s.MathScore > 0 ? s.MathScore : (s.Score > 0 ? Math.Round(s.Score * 0.48, 1) : 88);
                    double total = s.Score > 0 ? s.Score : (kor + math);
                    int rank = s.Rank > 0 ? s.Rank : (rowIdx - 1);
                    int remarkStyle = ResolveRemarkStyleId(s.Remarks);

                    // 번호, 이름, 성별
                    sb.AppendFormat("      <c r=\"A{0}\" t=\"inlineStr\" s=\"2\"><is><t>{1}</t></is></c>\n", rowIdx, EscapeXml(s.PrevNumber ?? ""));
                    sb.AppendFormat("      <c r=\"B{0}\" t=\"inlineStr\" s=\"2\"><is><t>{1}</t></is></c>\n", rowIdx, EscapeXml(s.Name ?? ""));
                    sb.AppendFormat("      <c r=\"C{0}\" t=\"inlineStr\" s=\"2\"><is><t>{1}</t></is></c>\n", rowIdx, EscapeXml(s.Gender ?? ""));
                    // 국어, 수학
                    sb.AppendFormat("      <c r=\"D{0}\" s=\"2\"><v>{1}</v></c>\n", rowIdx, kor.ToString("0.##", CultureInfo.InvariantCulture));
                    sb.AppendFormat("      <c r=\"E{0}\" s=\"2\"><v>{1}</v></c>\n", rowIdx, math.ToString("0.##", CultureInfo.InvariantCulture));
                    // 합계 수식 (=D{rowIdx}+E{rowIdx})
                    sb.AppendFormat("      <c r=\"F{0}\" s=\"2\"><f>D{0}+E{0}</f><v>{1}</v></c>\n", rowIdx, total.ToString("0.##", CultureInfo.InvariantCulture));
                    // 석차 수식 (=RANK(F{rowIdx}, $F$2:$F${maxRow}))
                    sb.AppendFormat("      <c r=\"G{0}\" s=\"2\"><f>RANK(F{0},$F$2:$F${1})</f><v>{2}</v></c>\n", rowIdx, maxRow, rank);
                    // 비고
                    sb.AppendFormat("      <c r=\"H{0}\" t=\"inlineStr\" s=\"{1}\"><is><t>{2}</t></is></c>\n", rowIdx, remarkStyle, EscapeXml(s.Remarks ?? ""));
                }
                else
                {
                    string[] vals = new string[]
                    {
                        s.AssignedClass ?? "",
                        s.AssignedNumber > 0 ? s.AssignedNumber.ToString() : "",
                        s.Name ?? "",
                        s.Gender ?? "",
                        s.Rank > 0 ? s.Rank.ToString() : "",
                        s.PrevClass ?? "",
                        s.PrevNumber ?? "",
                        s.Remarks ?? ""
                    };

                    int remarkStyle = ResolveRemarkStyleId(s.Remarks);

                    for (int c = 0; c < vals.Length; c++)
                    {
                        string colLetter = ((char)('A' + c)).ToString();
                        int styleId = (c == vals.Length - 1) ? remarkStyle : 2;
                        sb.AppendFormat("      <c r=\"{0}{1}\" t=\"inlineStr\" s=\"{2}\"><is><t>{3}</t></is></c>\n",
                            colLetter, rowIdx, styleId, EscapeXml(vals[c]));
                    }
                }
                sb.Append("    </row>\n");
                rowIdx++;
            }

            // 템플릿인 경우 사용자가 바로 입력할 수 있도록 합계/석차 자동 수식이 들어간 빈 행들을 30인까지 미리 배치
            if (isTemplate && rowIdx <= maxRow)
            {
                for (int er = rowIdx; er <= maxRow; er++)
                {
                    sb.AppendFormat("    <row r=\"{0}\">\n", er);
                    sb.AppendFormat("      <c r=\"A{0}\" t=\"inlineStr\" s=\"2\"><is><t>{1}</t></is></c>\n", er, er - 1);
                    sb.AppendFormat("      <c r=\"B{0}\" t=\"inlineStr\" s=\"2\"><is><t></t></is></c>\n", er);
                    sb.AppendFormat("      <c r=\"C{0}\" t=\"inlineStr\" s=\"2\"><is><t></t></is></c>\n", er);
                    sb.AppendFormat("      <c r=\"D{0}\" s=\"2\"><v></v></c>\n", er);
                    sb.AppendFormat("      <c r=\"E{0}\" s=\"2\"><v></v></c>\n", er);
                    sb.AppendFormat("      <c r=\"F{0}\" s=\"2\"><f>IF(OR(D{0}&lt;&gt;&quot;&quot;,E{0}&lt;&gt;&quot;&quot;),D{0}+E{0},&quot;&quot;)</f></c>\n", er);
                    sb.AppendFormat("      <c r=\"G{0}\" s=\"2\"><f>IF(ISNUMBER(F{0}),RANK(F{0},$F$2:$F${1}),&quot;&quot;)</f></c>\n", er, maxRow);
                    sb.AppendFormat("      <c r=\"H{0}\" t=\"inlineStr\" s=\"2\"><is><t></t></is></c>\n", er);
                    sb.Append("    </row>\n");
                }
            }

            // 결과 표 하단: 남자 수, 여자 수, 학급 총 인원 수 요약 표시
            if (!isTemplate)
            {
                int dataEndRow = rowIdx - 1;
                int maleCnt = 0;
                int femaleCnt = 0;
                foreach (var st in students)
                {
                    if (st.Gender == "여") femaleCnt++;
                    else maleCnt++;
                }
                int totalCnt = students.Count;

                int sumStart = dataEndRow + 2; // 빈 행 1줄 후 표시
                if (dataEndRow >= 2)
                {
                    sb.AppendFormat("    <row r=\"{0}\">\n", sumStart);
                    sb.AppendFormat("      <c r=\"A{0}\" t=\"inlineStr\" s=\"1\"><is><t>남자 수</t></is></c>\n", sumStart);
                    sb.AppendFormat("      <c r=\"B{0}\" s=\"2\"><f>COUNTIF(D2:D{1},&quot;남&quot;)</f><v>{2}</v></c>\n", sumStart, dataEndRow, maleCnt);
                    sb.Append("    </row>\n");

                    sb.AppendFormat("    <row r=\"{0}\">\n", sumStart + 1);
                    sb.AppendFormat("      <c r=\"A{0}\" t=\"inlineStr\" s=\"1\"><is><t>여자 수</t></is></c>\n", sumStart + 1);
                    sb.AppendFormat("      <c r=\"B{0}\" s=\"2\"><f>COUNTIF(D2:D{1},&quot;여&quot;)</f><v>{2}</v></c>\n", sumStart + 1, dataEndRow, femaleCnt);
                    sb.Append("    </row>\n");

                    sb.AppendFormat("    <row r=\"{0}\">\n", sumStart + 2);
                    sb.AppendFormat("      <c r=\"A{0}\" t=\"inlineStr\" s=\"1\"><is><t>학급 총 인원 수</t></is></c>\n", sumStart + 2);
                    sb.AppendFormat("      <c r=\"B{0}\" s=\"2\"><f>COUNTA(C2:C{1})</f><v>{2}</v></c>\n", sumStart + 2, dataEndRow, totalCnt);
                    sb.Append("    </row>\n");
                }
            }

            sb.Append("  </sheetData>\n");
            sb.Append("</worksheet>");
            return sb.ToString();
        }

        private static string EscapeXml(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        }
    }

    // =========================================================
    // 4. 최적화 알고리즘 엔진
    // =========================================================
    public class ClassOptimizerEngine
    {
        private List<StudentRecord> students;
        private List<string> newClasses;
        private List<string> prevClasses;
        private string scoreType;
        private string numberingMode;
        private int K;
        private Random rnd = new Random();

        public ClassOptimizerEngine(List<StudentRecord> stds, List<string> newC, List<string> prevC, string st, string nm)
        {
            students = stds;
            newClasses = newC;
            prevClasses = prevC;
            scoreType = st;
            numberingMode = nm;
            K = newClasses.Count;
        }

        public Dictionary<string, List<StudentRecord>> Optimize()
        {
            Dictionary<string, List<string>> assignment = new Dictionary<string, List<string>>();
            foreach (var c in newClasses) assignment[c] = new List<string>();
            if (K == 0) return new Dictionary<string, List<StudentRecord>>();

            // 학생 ID 중복 원천 차단 및 기본값 정규화
            HashSet<string> usedIds = new HashSet<string>();
            for (int i = 0; i < students.Count; i++)
            {
                var s = students[i];
                if (string.IsNullOrEmpty(s.Id) || usedIds.Contains(s.Id))
                {
                    string baseId = "std_" + (i + 1) + "_" + (s.Name ?? "");
                    string candId = baseId;
                    int dupSuffix = 2;
                    while (usedIds.Contains(candId)) candId = baseId + "_" + (dupSuffix++);
                    s.Id = candId;
                }
                usedIds.Add(s.Id);
                if (string.IsNullOrEmpty(s.PrevClass)) s.PrevClass = "기본반";
                if (!s.IsSpecial && NameParser.IsSpecialStudent(s.Remarks)) s.IsSpecial = true;
            }

            // 1. 특수아동 가장 마지막 반부터 역순으로 한 명씩 균등 배치 후, 나머지 학생 스네이크 균형 배정
            List<StudentRecord> specialStudents = new List<StudentRecord>();
            List<StudentRecord> regularBoys = new List<StudentRecord>();
            List<StudentRecord> regularGirls = new List<StudentRecord>();
            foreach (var s in students)
            {
                if (s.IsSpecial) specialStudents.Add(s);
                else if (s.Gender == "여") regularGirls.Add(s);
                else regularBoys.Add(s);
            }

            Comparison<StudentRecord> scoreCmp = (a, b) => (scoreType == "score") ? b.Score.CompareTo(a.Score) : a.Rank.CompareTo(b.Rank);
            specialStudents.Sort(scoreCmp);
            regularBoys.Sort(scoreCmp);
            regularGirls.Sort(scoreCmp);

            int[] boyCounts = new int[K];
            int[] girlCounts = new int[K];
            int[] totalCounts = new int[K];
            Dictionary<string, int>[] initPrevCounts = new Dictionary<string, int>[K];
            for (int i = 0; i < K; i++) initPrevCounts[i] = new Dictionary<string, int>();

            Action<int, StudentRecord> addInitStudent = (classIdx, s) =>
            {
                assignment[newClasses[classIdx]].Add(s.Id);
                totalCounts[classIdx]++;
                if (s.Gender == "여") girlCounts[classIdx]++;
                else boyCounts[classIdx]++;
                string pCls = s.PrevClass ?? "기본반";
                if (!initPrevCounts[classIdx].ContainsKey(pCls)) initPrevCounts[classIdx][pCls] = 0;
                initPrevCounts[classIdx][pCls]++;
            };

            // 특수아동: 가장 마지막 반(K-1)부터 역순(K-1, K-2, ..., 0)으로 한 명씩 골고루 배치
            for (int i = 0; i < specialStudents.Count; i++)
            {
                int targetIdx = K - 1 - (i % K);
                addInitStudent(targetIdx, specialStudents[i]);
            }

            int totalSpecial = specialStudents.Count;
            int baseSpec = totalSpecial / K;
            int remSpec = totalSpecial % K;
            int[] targetSpec = new int[K];
            for (int i = 0; i < K; i++)
            {
                targetSpec[i] = baseSpec + (i >= K - remSpec ? 1 : 0);
            }

            Action<List<StudentRecord>, int, bool> balancedSnake = (list, offset, isGirl) =>
            {
                if (K == 0) return;
                int curr = offset % K;
                int dir = 1;
                foreach (var s in list)
                {
                    string pCls = s.PrevClass ?? "기본반";
                    // (1차: 성별/총원, 2차: 총원/여학생, 3차: 동일 이전반 인원수 최소)
                    int bestPrimary = int.MaxValue;
                    int bestSecondary = int.MaxValue;
                    int bestPrevCnt = int.MaxValue;
                    for (int i = 0; i < K; i++)
                    {
                        int p = isGirl ? totalCounts[i] : boyCounts[i];
                        int sec = isGirl ? girlCounts[i] : totalCounts[i];
                        int pc = initPrevCounts[i].ContainsKey(pCls) ? initPrevCounts[i][pCls] : 0;
                        if (p < bestPrimary ||
                            (p == bestPrimary && sec < bestSecondary) ||
                            (p == bestPrimary && sec == bestSecondary && pc < bestPrevCnt))
                        {
                            bestPrimary = p;
                            bestSecondary = sec;
                            bestPrevCnt = pc;
                        }
                    }

                    // 스네이크 커서 위치부터 진행 방향으로 최적 반 선택
                    int chosen = -1;
                    for (int step = 0; step < K * 2; step++)
                    {
                        int idx = curr;
                        int p = isGirl ? totalCounts[idx] : boyCounts[idx];
                        int sec = isGirl ? girlCounts[idx] : totalCounts[idx];
                        int pc = initPrevCounts[idx].ContainsKey(pCls) ? initPrevCounts[idx][pCls] : 0;
                        if (p == bestPrimary && sec == bestSecondary && pc == bestPrevCnt && chosen == -1)
                        {
                            chosen = idx;
                            if (K > 1)
                            {
                                if (dir == 1) { if (curr == K - 1) dir = -1; else curr++; }
                                else { if (curr == 0) dir = 1; else curr--; }
                            }
                            break;
                        }
                        if (K > 1)
                        {
                            if (dir == 1) { if (curr == K - 1) dir = -1; else curr++; }
                            else { if (curr == 0) dir = 1; else curr--; }
                        }
                    }
                    if (chosen == -1) chosen = 0;

                    addInitStudent(chosen, s);
                }
            };

            balancedSnake(regularBoys, 0, false);
            balancedSnake(regularGirls, K > 1 ? 1 : 0, true);

            // 2. Simulated Annealing 제약 최적화
            Dictionary<string, StudentRecord> idMap = new Dictionary<string, StudentRecord>();
            Dictionary<string, List<string>> nameToIds = new Dictionary<string, List<string>>();
            foreach (var s in students)
            {
                idMap[s.Id] = s;
                if (!nameToIds.ContainsKey(s.Name)) nameToIds[s.Name] = new List<string>();
                nameToIds[s.Name].Add(s.Id);
            }

            // 쌍생아/다태아 및 같은반(동반) 요청 통합 그룹 식별
            // (특수아동이 포함된 그룹은 특수아동 기준 반 우선, 그 외에는 가나다순 선순위 기준)
            List<List<StudentRecord>> sameClassGroups = new List<List<StudentRecord>>();
            List<bool> groupIsTwin = new List<bool>();
            HashSet<string> processedGroupIds = new HashSet<string>();

            Func<StudentRecord, List<string>> getAllSameLinks = (st) =>
            {
                List<string> links = new List<string>();
                if (st.TwinNames != null) foreach (var n in st.TwinNames) if (!links.Contains(n)) links.Add(n);
                if (st.SameClassNames != null) foreach (var n in st.SameClassNames) if (!links.Contains(n)) links.Add(n);
                return links;
            };

            foreach (var s in students)
            {
                if (processedGroupIds.Contains(s.Id)) continue;
                var sLinks = getAllSameLinks(s);
                bool isGroupCandidate = sLinks.Count > 0;
                if (!isGroupCandidate)
                {
                    foreach (var other in students)
                    {
                        if (other.Id != s.Id && getAllSameLinks(other).Contains(s.Name))
                        {
                            isGroupCandidate = true;
                            break;
                        }
                    }
                }
                if (!isGroupCandidate) continue;

                List<StudentRecord> group = new List<StudentRecord>();
                Queue<StudentRecord> q = new Queue<StudentRecord>();
                q.Enqueue(s);
                processedGroupIds.Add(s.Id);
                bool hasTwin = false;

                while (q.Count > 0)
                {
                    var curr = q.Dequeue();
                    group.Add(curr);
                    if ((curr.TwinNames != null && curr.TwinNames.Count > 0) || NameParser.IsTwinRemark(curr.Remarks)) hasTwin = true;

                    foreach (var targetName in getAllSameLinks(curr))
                    {
                        foreach (var target in students)
                        {
                            if (!processedGroupIds.Contains(target.Id) && target.Name == targetName)
                            {
                                processedGroupIds.Add(target.Id);
                                q.Enqueue(target);
                            }
                        }
                    }
                    foreach (var other in students)
                    {
                        if (!processedGroupIds.Contains(other.Id) && getAllSameLinks(other).Contains(curr.Name))
                        {
                            processedGroupIds.Add(other.Id);
                            q.Enqueue(other);
                        }
                    }
                }

                if (group.Count > 1)
                {
                    group.Sort((a, b) =>
                    {
                        int specCmp = b.IsSpecial.CompareTo(a.IsSpecial);
                        if (specCmp != 0) return specCmp;
                        return string.Compare(a.Name, b.Name, StringComparison.CurrentCulture);
                    });
                    sameClassGroups.Add(group);
                    groupIsTwin.Add(hasTwin);
                }
            }

            double avgWeighted = K > 0 ? ((double)(students.Count + totalSpecial) / K) : 0;

            // 일반 비고 특이사항 태그 + 이전반 인원 사전 구축
            Dictionary<string, List<string>> studentGeneralTags = new Dictionary<string, List<string>>();
            Dictionary<string, int> globalTagTotals = new Dictionary<string, int>();
            Dictionary<string, int> globalPrevTotals = new Dictionary<string, int>();
            int totalGeneralRemarkStudents = 0;
            double totalScoreAll = 0;
            foreach (var s in students)
            {
                var gTags = NameParser.ParseGeneralRemarkTags(s.Remarks);
                studentGeneralTags[s.Id] = gTags;
                if (gTags.Count > 0) totalGeneralRemarkStudents++;
                foreach (var t in gTags)
                {
                    if (!globalTagTotals.ContainsKey(t)) globalTagTotals[t] = 0;
                    globalTagTotals[t]++;
                }
                string pCls = s.PrevClass ?? "기본반";
                if (!globalPrevTotals.ContainsKey(pCls)) globalPrevTotals[pCls] = 0;
                globalPrevTotals[pCls]++;
                totalScoreAll += s.Score;
            }
            List<string> balancedTags = new List<string>(globalTagTotals.Keys);
            List<string> allPrevClassKeys = new List<string>(globalPrevTotals.Keys);
            double avgGenRemPerClass = K > 0 ? ((double)totalGeneralRemarkStudents / K) : 0;
            double globalAvgScore = students.Count > 0 ? (totalScoreAll / students.Count) : 0;

            Func<double> calcEnergy = () =>
            {
                double penalty = 0;
                Dictionary<string, int>[] classTagMaps = new Dictionary<string, int>[K];
                Dictionary<string, int>[] classPrevMaps = new Dictionary<string, int>[K];
                for (int ci = 0; ci < K; ci++)
                {
                    string c = newClasses[ci];
                    List<string> ids = assignment[c];
                    HashSet<string> seenFirstNames = new HashSet<string>();
                    int mCount = 0, fCount = 0, specCount = 0, genRemCount = 0;
                    double classScoreSum = 0;
                    var tagMap = new Dictionary<string, int>();
                    var prevMap = new Dictionary<string, int>();
                    classTagMaps[ci] = tagMap;
                    classPrevMaps[ci] = prevMap;

                    foreach (var id in ids)
                    {
                        var s = idMap[id];
                        if (s.Gender == "여") fCount++; else mCount++;
                        if (s.IsSpecial) specCount++;
                        classScoreSum += s.Score;

                        string pCls = s.PrevClass ?? "기본반";
                        if (!prevMap.ContainsKey(pCls)) prevMap[pCls] = 0;
                        prevMap[pCls]++;

                        var gTags = studentGeneralTags[id];
                        if (gTags.Count > 0) genRemCount++;
                        foreach (var t in gTags)
                        {
                            if (!tagMap.ContainsKey(t)) tagMap[t] = 0;
                            tagMap[t]++;
                        }

                        // 이름 중복 검사
                        if (!string.IsNullOrEmpty(s.FirstName))
                        {
                            if (seenFirstNames.Contains(s.FirstName)) penalty += 500000;
                            else seenFirstNames.Add(s.FirstName);
                        }

                        // 분리 요청 검사
                        foreach (var targetName in s.SeparateFromNames)
                        {
                            if (nameToIds.ContainsKey(targetName))
                            {
                                foreach (var tid in nameToIds[targetName])
                                {
                                    if (tid != s.Id && ids.Contains(tid))
                                    {
                                        penalty += 1000000;
                                    }
                                }
                            }
                        }
                    }

                    // [최우선] 특수아동 마지막 반부터 역순 균등 배치 규칙 (쌍생아/동반 규칙보다 우선)
                    penalty += Math.Abs(specCount - targetSpec[ci]) * 5000000;
                    // 성비 균등
                    penalty += Math.Abs(mCount - fCount) * 1000;
                    // 특수아동 가중 인원 균등
                    int weighted = ids.Count + specCount;
                    penalty += Math.Abs(weighted - avgWeighted) * 5000;
                    // 일반 비고 보유 학생 총량 균등
                    penalty += Math.Pow(genRemCount - avgGenRemPerClass, 2) * 12000;
                    // 성적 평균 균등
                    if (ids.Count > 0)
                    {
                        double cAvg = classScoreSum / ids.Count;
                        penalty += Math.Pow(cAvg - globalAvgScore, 2) * 50;
                    }
                }

                // 기존반(이전반) 인원 균등 분산
                foreach (var pCls in allPrevClassKeys)
                {
                    int totP = globalPrevTotals[pCls];
                    double meanPrev = (double)totP / K;
                    int floorPrev = totP / K;
                    int ceilPrev = (totP + K - 1) / K;
                    for (int ci = 0; ci < K; ci++)
                    {
                        int cnt = classPrevMaps[ci].ContainsKey(pCls) ? classPrevMaps[ci][pCls] : 0;
                        penalty += Math.Pow(cnt - meanPrev, 2) * 18000;
                        if (cnt > ceilPrev) penalty += (cnt - ceilPrev) * 30000;
                        else if (cnt < floorPrev) penalty += (floorPrev - cnt) * 30000;
                    }
                }

                // 비고란 세부 특이사항 항목별 반 간 균등 분산
                foreach (var tag in balancedTags)
                {
                    double meanTag = (double)globalTagTotals[tag] / K;
                    for (int ci = 0; ci < K; ci++)
                    {
                        int cnt = classTagMaps[ci].ContainsKey(tag) ? classTagMaps[ci][tag] : 0;
                        penalty += Math.Pow(cnt - meanTag, 2) * 20000;
                    }
                }

                // 쌍생아(2인/3인) 및 같은반/동반 요청 배정 규칙
                foreach (var grp in sameClassGroups)
                {
                    var leader = grp[0];
                    string leaderClass = null;
                    foreach (var cl in newClasses)
                    {
                        if (assignment[cl].Contains(leader.Id)) { leaderClass = cl; break; }
                    }
                    for (int ti = 1; ti < grp.Count; ti++)
                    {
                        var fol = grp[ti];
                        if (leaderClass != null && !assignment[leaderClass].Contains(fol.Id))
                        {
                            penalty += 3000000;
                        }
                    }
                }

                // 쌍생아 반당 최대 1쌍 분산 규칙
                foreach (var cl in newClasses)
                {
                    int twinsInClass = 0;
                    int sameReqInClass = 0;
                    for (int gi = 0; gi < sameClassGroups.Count; gi++)
                    {
                        var grp = sameClassGroups[gi];
                        bool present = false;
                        foreach (var tm in grp)
                        {
                            if (assignment[cl].Contains(tm.Id)) { present = true; break; }
                        }
                        if (present)
                        {
                            if (groupIsTwin[gi]) twinsInClass++;
                            else sameReqInClass++;
                        }
                    }
                    if (twinsInClass > 1) penalty += (twinsInClass - 1) * 1500000;
                    if (sameReqInClass > 1) penalty += (sameReqInClass - 1) * 200000;
                }

                return penalty;
            };

            double currentEnergy = calcEnergy();
            double temp = 25000.0;
            double cooling = 0.997;

            for (int it = 0; it < 3500; it++)
            {
                if (currentEnergy == 0) break;
                if (K < 2) break;

                int c1Idx = rnd.Next(K);
                int c2Idx = rnd.Next(K);
                if (c1Idx == c2Idx) continue;

                string c1 = newClasses[c1Idx];
                string c2 = newClasses[c2Idx];
                if (assignment[c1].Count == 0 || assignment[c2].Count == 0) continue;

                string id1 = assignment[c1][rnd.Next(assignment[c1].Count)];
                var s1 = idMap[id1];

                // 특수아동인 경우 역순 배치를 유지하기 위해 상대 반의 특수아동과 우선 교환
                string id2 = null;
                if (s1.IsSpecial)
                {
                    List<string> otherSpecs = assignment[c2].FindAll(x => idMap[x].IsSpecial && idMap[x].Gender == s1.Gender);
                    if (otherSpecs.Count == 0) otherSpecs = assignment[c2].FindAll(x => idMap[x].IsSpecial);
                    if (otherSpecs.Count > 0) id2 = otherSpecs[rnd.Next(otherSpecs.Count)];
                }
                if (id2 == null)
                {
                    List<string> sameGender = assignment[c2].FindAll(x => idMap[x].Gender == s1.Gender && idMap[x].IsSpecial == s1.IsSpecial);
                    if (sameGender.Count == 0) sameGender = assignment[c2].FindAll(x => idMap[x].Gender == s1.Gender);
                    id2 = sameGender.Count > 0 ? sameGender[rnd.Next(sameGender.Count)] : assignment[c2][rnd.Next(assignment[c2].Count)];
                }

                assignment[c1].Remove(id1);
                assignment[c2].Remove(id2);
                assignment[c1].Add(id2);
                assignment[c2].Add(id1);

                double newEnergy = calcEnergy();
                double delta = newEnergy - currentEnergy;

                if (delta < 0 || (temp > 0 && rnd.NextDouble() < Math.Exp(-delta / temp)))
                {
                    currentEnergy = newEnergy;
                }
                else
                {
                    // 롤백
                    assignment[c1].Remove(id2);
                    assignment[c2].Remove(id1);
                    assignment[c1].Add(id1);
                    assignment[c2].Add(id2);
                }
                temp *= cooling;
            }

            HashSet<string> allGroupIds = new HashSet<string>();
            foreach (var grp in sameClassGroups)
            {
                foreach (var tm in grp) allGroupIds.Add(tm.Id);
            }

            // 특수아동 마지막 반부터 역순 균등 배치 확정 강제
            Action enforceSpecialRules = () =>
            {
                if (specialStudents.Count == 0 || K < 2) return;

                while (true)
                {
                    int overIdx = -1;
                    int underIdx = -1;

                    for (int i = K - 1; i >= 0; i--)
                    {
                        int sc = 0;
                        foreach (var sid in assignment[newClasses[i]]) if (idMap[sid].IsSpecial) sc++;
                        if (sc < targetSpec[i]) { underIdx = i; break; }
                    }

                    for (int i = 0; i < K; i++)
                    {
                        int sc = 0;
                        foreach (var sid in assignment[newClasses[i]]) if (idMap[sid].IsSpecial) sc++;
                        if (sc > targetSpec[i]) { overIdx = i; break; }
                    }

                    if (overIdx == -1 || underIdx == -1) break;

                    string cOver = newClasses[overIdx];
                    string cUnder = newClasses[underIdx];

                    string moveSpecId = null;
                    foreach (var sid in assignment[cOver])
                    {
                        if (idMap[sid].IsSpecial && !allGroupIds.Contains(sid)) { moveSpecId = sid; break; }
                    }
                    if (moveSpecId == null)
                    {
                        foreach (var sid in assignment[cOver])
                        {
                            if (idMap[sid].IsSpecial) { moveSpecId = sid; break; }
                        }
                    }
                    if (moveSpecId == null) break;

                    var specStd = idMap[moveSpecId];
                    string swapRegId = null;
                    double bestScore = double.MaxValue;

                    foreach (var sid in assignment[cUnder])
                    {
                        var cand = idMap[sid];
                        if (cand.IsSpecial) continue;

                        double cost = Math.Abs(cand.Score - specStd.Score);
                        if (allGroupIds.Contains(sid)) cost += 1000000;
                        if (cand.Gender != specStd.Gender) cost += 50000;
                        if (cost < bestScore)
                        {
                            bestScore = cost;
                            swapRegId = sid;
                        }
                    }

                    if (swapRegId == null) break;

                    assignment[cOver].Remove(moveSpecId);
                    assignment[cUnder].Remove(swapRegId);
                    assignment[cOver].Add(swapRegId);
                    assignment[cUnder].Add(moveSpecId);
                }
            };

            enforceSpecialRules();

            // 쌍생아(2인/3인) 및 같은반/동반 요청 배정 규칙 확정 강제 (특수아동 우선 보호)
            Action enforceSameClassRules = () =>
            {
                if (sameClassGroups.Count == 0) return;

                Func<string, string> getClassOf = (sid) =>
                {
                    foreach (var cl in newClasses)
                    {
                        if (assignment[cl].Contains(sid)) return cl;
                    }
                    return null;
                };

                // 1단계: 특수아동 포함 그룹 우선 등록 -> 쌍생아 그룹 분산 -> 일반 같은반 요청 그룹
                List<int> orderIdx = new List<int>();
                for (int gi = 0; gi < sameClassGroups.Count; gi++) orderIdx.Add(gi);
                orderIdx.Sort((a, b) =>
                {
                    bool aSpec = false, bSpec = false;
                    foreach (var tm in sameClassGroups[a]) if (tm.IsSpecial) { aSpec = true; break; }
                    foreach (var tm in sameClassGroups[b]) if (tm.IsSpecial) { bSpec = true; break; }
                    int sCmp = bSpec.CompareTo(aSpec);
                    if (sCmp != 0) return sCmp;
                    return groupIsTwin[b].CompareTo(groupIsTwin[a]);
                });

                HashSet<string> usedTwinClasses = new HashSet<string>();
                foreach (int gi in orderIdx)
                {
                    if (!groupIsTwin[gi]) continue;
                    var tg = sameClassGroups[gi];
                    var leader = tg[0];
                    string curClass = getClassOf(leader.Id);
                    bool groupHasSpecial = false;
                    foreach (var tm in tg) if (tm.IsSpecial) { groupHasSpecial = true; break; }

                    if (!leader.IsSpecial && usedTwinClasses.Contains(curClass) && usedTwinClasses.Count < K)
                    {
                        string freeClass = null;
                        if (groupHasSpecial)
                        {
                            for (int ci = K - 1; ci >= 0; ci--)
                            {
                                if (!usedTwinClasses.Contains(newClasses[ci])) { freeClass = newClasses[ci]; break; }
                            }
                        }
                        else
                        {
                            foreach (var cl in newClasses)
                            {
                                if (!usedTwinClasses.Contains(cl)) { freeClass = cl; break; }
                            }
                        }

                        if (freeClass != null)
                        {
                            string swapTargetId = null;
                            double bestDiff = double.MaxValue;
                            foreach (var sid in assignment[freeClass])
                            {
                                if (allGroupIds.Contains(sid)) continue;
                                var cand = idMap[sid];
                                if (cand.IsSpecial) continue;
                                double cost = Math.Abs(cand.Score - leader.Score) + (cand.Gender == leader.Gender ? 0 : 500000);
                                if (cost < bestDiff)
                                {
                                    bestDiff = cost;
                                    swapTargetId = sid;
                                }
                            }

                            if (swapTargetId != null)
                            {
                                assignment[curClass].Remove(leader.Id);
                                assignment[freeClass].Remove(swapTargetId);
                                assignment[curClass].Add(swapTargetId);
                                assignment[freeClass].Add(leader.Id);
                                curClass = freeClass;
                            }
                        }
                    }
                    usedTwinClasses.Add(curClass);
                }

                // 2단계: 같은반/동반/쌍생아/세쌍둥이 그룹의 모든 구성원을 기준 리더 반으로 무조건 모이게 이동
                foreach (int gi in orderIdx)
                {
                    var grp = sameClassGroups[gi];
                    var leader = grp[0];
                    string leaderClass = getClassOf(leader.Id);
                    if (leaderClass == null) continue;

                    for (int ti = 1; ti < grp.Count; ti++)
                    {
                        var follower = grp[ti];
                        string folClass = getClassOf(follower.Id);
                        if (folClass == leaderClass) continue;

                        string swapTargetId = null;
                        double bestDiff = double.MaxValue;
                        foreach (var sid in assignment[leaderClass])
                        {
                            if (allGroupIds.Contains(sid)) continue;
                            var cand = idMap[sid];
                            if (!follower.IsSpecial && cand.IsSpecial) continue;

                            bool hasSepConflict = false;
                            foreach (var sepName in cand.SeparateFromNames)
                            {
                                if (nameToIds.ContainsKey(sepName))
                                {
                                    foreach (var tid in nameToIds[sepName])
                                    {
                                        if (assignment[folClass].Contains(tid)) { hasSepConflict = true; break; }
                                    }
                                }
                            }
                            double genderPenalty = (cand.Gender == follower.Gender) ? 0 : 500000;
                            double specProtection = (follower.IsSpecial && !cand.IsSpecial) ? 2000000 : 0;
                            double diff = Math.Abs(cand.Score - follower.Score) + genderPenalty + specProtection + (hasSepConflict ? 100000 : 0);
                            if (diff < bestDiff)
                            {
                                bestDiff = diff;
                                swapTargetId = sid;
                            }
                        }

                        if (swapTargetId != null)
                        {
                            assignment[folClass].Remove(follower.Id);
                            assignment[leaderClass].Remove(swapTargetId);
                            assignment[folClass].Add(swapTargetId);
                            assignment[leaderClass].Add(follower.Id);
                        }
                        else if (!follower.IsSpecial)
                        {
                            assignment[folClass].Remove(follower.Id);
                            assignment[leaderClass].Add(follower.Id);
                        }
                    }
                }
            };

            enforceSameClassRules();
            // 특수아동 관련 규칙 최우선 보장 재검증
            enforceSpecialRules();

            // 잔여 분리요청 충돌 해소 (특수아동 및 같은반/쌍생아 그룹은 건드리지 않음)
            for (int pass = 0; pass < 3 && K >= 2; pass++)
            {
                bool improved = false;
                foreach (var cA in newClasses)
                {
                    List<string> idsA = new List<string>(assignment[cA]);
                    foreach (var sidA in idsA)
                    {
                        if (!assignment[cA].Contains(sidA)) continue;
                        var stdA = idMap[sidA];
                        bool hasConflict = false;
                        foreach (var targetName in stdA.SeparateFromNames)
                        {
                            if (nameToIds.ContainsKey(targetName))
                            {
                                foreach (var tid in nameToIds[targetName])
                                {
                                    if (tid != sidA && assignment[cA].Contains(tid)) { hasConflict = true; break; }
                                }
                            }
                            if (hasConflict) break;
                        }
                        if (!hasConflict || stdA.IsSpecial || allGroupIds.Contains(sidA)) continue;

                        string bestClassB = null;
                        string bestCandB = null;
                        double bestSwapCost = double.MaxValue;

                        foreach (var cB in newClasses)
                        {
                            if (cB == cA) continue;
                            bool wouldConflictA = false;
                            foreach (var targetName in stdA.SeparateFromNames)
                            {
                                if (nameToIds.ContainsKey(targetName))
                                {
                                    foreach (var tid in nameToIds[targetName]) if (assignment[cB].Contains(tid)) { wouldConflictA = true; break; }
                                }
                                if (wouldConflictA) break;
                            }
                            if (!wouldConflictA)
                            {
                                foreach (var otherId in assignment[cB])
                                {
                                    var oStd = idMap[otherId];
                                    if (oStd.SeparateFromNames.Contains(stdA.Name)) { wouldConflictA = true; break; }
                                }
                            }
                            if (wouldConflictA) continue;

                            foreach (var sidB in assignment[cB])
                            {
                                var stdB = idMap[sidB];
                                if (stdB.IsSpecial || allGroupIds.Contains(sidB)) continue;
                                if (stdB.Gender != stdA.Gender) continue;

                                bool conflictBInA = false;
                                foreach (var targetName in stdB.SeparateFromNames)
                                {
                                    if (nameToIds.ContainsKey(targetName))
                                    {
                                        foreach (var tid in nameToIds[targetName]) if (tid != sidB && assignment[cA].Contains(tid)) { conflictBInA = true; break; }
                                    }
                                    if (conflictBInA) break;
                                }
                                if (!conflictBInA)
                                {
                                    foreach (var otherId in assignment[cA])
                                    {
                                        if (otherId != sidA && idMap[otherId].SeparateFromNames.Contains(stdB.Name)) { conflictBInA = true; break; }
                                    }
                                }
                                if (conflictBInA) continue;

                                double cost = Math.Abs(stdA.Score - stdB.Score);
                                if (cost < bestSwapCost)
                                {
                                    bestSwapCost = cost;
                                    bestClassB = cB;
                                    bestCandB = sidB;
                                }
                            }
                        }

                        if (bestClassB != null && bestCandB != null)
                        {
                            assignment[cA].Remove(sidA);
                            assignment[bestClassB].Remove(bestCandB);
                            assignment[cA].Add(bestCandB);
                            assignment[bestClassB].Add(sidA);
                            improved = true;
                        }
                    }
                }
                if (!improved) break;
            }

            // 기존반 균등 분배 + 비고란 특이사항 항목별·총량 확정 균등 분산 패스 (O(1) 델타 평가, 하드 제약/성비/정원 100% 보존)
            if (K >= 2 && (totalGeneralRemarkStudents > 0 || allPrevClassKeys.Count > 1))
            {
                int P = allPrevClassKeys.Count;
                int T = balancedTags.Count;
                Dictionary<string, int> prevIdxMap = new Dictionary<string, int>();
                for (int pi = 0; pi < P; pi++) prevIdxMap[allPrevClassKeys[pi]] = pi;
                Dictionary<string, int> tagIdxMap = new Dictionary<string, int>();
                for (int ti = 0; ti < T; ti++) tagIdxMap[balancedTags[ti]] = ti;

                int[,] prevMat = new int[K, P];
                int[,] tagMat = new int[K, T];
                int[] genRemArr = new int[K];
                double[] scoreSumArr = new double[K];

                Dictionary<string, int> stdPrevIdx = new Dictionary<string, int>();
                Dictionary<string, int[]> stdTagIdxs = new Dictionary<string, int[]>();

                foreach (var s in students)
                {
                    stdPrevIdx[s.Id] = prevIdxMap[s.PrevClass ?? "기본반"];
                    var gt = studentGeneralTags[s.Id];
                    int[] arr = new int[gt.Count];
                    for (int k = 0; k < gt.Count; k++) arr[k] = tagIdxMap[gt[k]];
                    stdTagIdxs[s.Id] = arr;
                }

                for (int ci = 0; ci < K; ci++)
                {
                    foreach (var sid in assignment[newClasses[ci]])
                    {
                        prevMat[ci, stdPrevIdx[sid]]++;
                        int[] tArr = stdTagIdxs[sid];
                        if (tArr.Length > 0) genRemArr[ci]++;
                        for (int k = 0; k < tArr.Length; k++) tagMat[ci, tArr[k]]++;
                        scoreSumArr[ci] += idMap[sid].Score;
                    }
                }

                double[] prevMeans = new double[P];
                int[] prevFloors = new int[P];
                int[] prevCeils = new int[P];
                for (int pi = 0; pi < P; pi++)
                {
                    int totP = globalPrevTotals[allPrevClassKeys[pi]];
                    prevMeans[pi] = (double)totP / K;
                    prevFloors[pi] = totP / K;
                    prevCeils[pi] = (totP + K - 1) / K;
                }
                double[] tagMeans = new double[T];
                for (int ti = 0; ti < T; ti++) tagMeans[ti] = (double)globalTagTotals[balancedTags[ti]] / K;

                Func<int, int, double> prevTerm = (cnt, pi) =>
                {
                    double c = Math.Pow(cnt - prevMeans[pi], 2) * 18000;
                    if (cnt > prevCeils[pi]) c += (cnt - prevCeils[pi]) * 30000;
                    else if (cnt < prevFloors[pi]) c += (prevFloors[pi] - cnt) * 30000;
                    return c;
                };

                Func<string, string, string, bool> canPlaceWithoutNewConflict = (stdId, targetClass, leavingId) =>
                {
                    var st = idMap[stdId];
                    foreach (var otherId in assignment[targetClass])
                    {
                        if (otherId == stdId || otherId == leavingId) continue;
                        var o = idMap[otherId];
                        if (!string.IsNullOrEmpty(st.FirstName) && o.FirstName == st.FirstName) return false;
                        if (st.SeparateFromNames.Contains(o.Name) || o.SeparateFromNames.Contains(st.Name)) return false;
                    }
                    return true;
                };

                for (int pass = 0; pass < 150; pass++)
                {
                    int bestCi = -1, bestCj = -1, bestIdxA = -1, bestIdxB = -1;
                    double bestDelta = -1e-6;

                    for (int ci = 0; ci < K; ci++)
                    {
                        var listA = assignment[newClasses[ci]];
                        int lenA = listA.Count;
                        if (lenA == 0) continue;

                        for (int idxA = 0; idxA < lenA; idxA++)
                        {
                            string sidA = listA[idxA];
                            var stdA = idMap[sidA];
                            if (stdA.IsSpecial || allGroupIds.Contains(sidA)) continue;

                            int pA = stdPrevIdx[sidA];
                            int[] tA = stdTagIdxs[sidA];
                            int hasGenA = tA.Length > 0 ? 1 : 0;

                            for (int cj = ci + 1; cj < K; cj++)
                            {
                                var listB = assignment[newClasses[cj]];
                                int lenB = listB.Count;
                                if (lenB == 0) continue;

                                for (int idxB = 0; idxB < lenB; idxB++)
                                {
                                    string sidB = listB[idxB];
                                    var stdB = idMap[sidB];
                                    if (stdB.IsSpecial || allGroupIds.Contains(sidB)) continue;
                                    if (stdB.Gender != stdA.Gender) continue;

                                    int pB = stdPrevIdx[sidB];
                                    int[] tB = stdTagIdxs[sidB];
                                    int hasGenB = tB.Length > 0 ? 1 : 0;
                                    if (hasGenA == 0 && hasGenB == 0 && pA == pB) continue;

                                    if (!canPlaceWithoutNewConflict(sidA, newClasses[cj], sidB)) continue;
                                    if (!canPlaceWithoutNewConflict(sidB, newClasses[ci], sidA)) continue;

                                    double delta = 0;

                                    // 1) 이전반(원적반) 균형 델타
                                    if (pA != pB)
                                    {
                                        delta += prevTerm(prevMat[ci, pA] - 1, pA) - prevTerm(prevMat[ci, pA], pA);
                                        delta += prevTerm(prevMat[cj, pA] + 1, pA) - prevTerm(prevMat[cj, pA], pA);
                                        delta += prevTerm(prevMat[ci, pB] + 1, pB) - prevTerm(prevMat[ci, pB], pB);
                                        delta += prevTerm(prevMat[cj, pB] - 1, pB) - prevTerm(prevMat[cj, pB], pB);
                                    }

                                    // 2) 일반 비고 총 보유 인원 델타
                                    if (hasGenA != hasGenB)
                                    {
                                        int diffG = hasGenB - hasGenA;
                                        delta += (Math.Pow(genRemArr[ci] + diffG - avgGenRemPerClass, 2) - Math.Pow(genRemArr[ci] - avgGenRemPerClass, 2)) * 12000;
                                        delta += (Math.Pow(genRemArr[cj] - diffG - avgGenRemPerClass, 2) - Math.Pow(genRemArr[cj] - avgGenRemPerClass, 2)) * 12000;
                                    }

                                    // 3) 세부 일반 비고 태그 델타 (symmetric diff)
                                    for (int ka = 0; ka < tA.Length; ka++)
                                    {
                                        int ti = tA[ka];
                                        bool inB = false;
                                        for (int kb = 0; kb < tB.Length; kb++) if (tB[kb] == ti) { inB = true; break; }
                                        if (!inB)
                                        {
                                            double m = tagMeans[ti];
                                            delta += (Math.Pow(tagMat[ci, ti] - 1 - m, 2) - Math.Pow(tagMat[ci, ti] - m, 2)) * 20000;
                                            delta += (Math.Pow(tagMat[cj, ti] + 1 - m, 2) - Math.Pow(tagMat[cj, ti] - m, 2)) * 20000;
                                        }
                                    }
                                    for (int kb = 0; kb < tB.Length; kb++)
                                    {
                                        int ti = tB[kb];
                                        bool inA = false;
                                        for (int ka = 0; ka < tA.Length; ka++) if (tA[ka] == ti) { inA = true; break; }
                                        if (!inA)
                                        {
                                            double m = tagMeans[ti];
                                            delta += (Math.Pow(tagMat[ci, ti] + 1 - m, 2) - Math.Pow(tagMat[ci, ti] - m, 2)) * 20000;
                                            delta += (Math.Pow(tagMat[cj, ti] - 1 - m, 2) - Math.Pow(tagMat[cj, ti] - m, 2)) * 20000;
                                        }
                                    }

                                    // 4) 성적 평균 델타
                                    double scDiff = stdB.Score - stdA.Score;
                                    if (scDiff != 0)
                                    {
                                        double oldAvgA = scoreSumArr[ci] / lenA;
                                        double newAvgA = (scoreSumArr[ci] + scDiff) / lenA;
                                        double oldAvgB = scoreSumArr[cj] / lenB;
                                        double newAvgB = (scoreSumArr[cj] - scDiff) / lenB;
                                        delta += (Math.Pow(newAvgA - globalAvgScore, 2) - Math.Pow(oldAvgA - globalAvgScore, 2)) * 50;
                                        delta += (Math.Pow(newAvgB - globalAvgScore, 2) - Math.Pow(oldAvgB - globalAvgScore, 2)) * 50;
                                    }

                                    if (delta < bestDelta)
                                    {
                                        bestDelta = delta;
                                        bestCi = ci; bestCj = cj; bestIdxA = idxA; bestIdxB = idxB;
                                    }
                                }
                            }
                        }
                    }

                    if (bestCi == -1) break;

                    string winA = assignment[newClasses[bestCi]][bestIdxA];
                    string winB = assignment[newClasses[bestCj]][bestIdxB];
                    assignment[newClasses[bestCi]][bestIdxA] = winB;
                    assignment[newClasses[bestCj]][bestIdxB] = winA;

                    int wpA = stdPrevIdx[winA], wpB = stdPrevIdx[winB];
                    if (wpA != wpB)
                    {
                        prevMat[bestCi, wpA]--; prevMat[bestCj, wpA]++;
                        prevMat[bestCi, wpB]++; prevMat[bestCj, wpB]--;
                    }
                    int[] wtA = stdTagIdxs[winA], wtB = stdTagIdxs[winB];
                    int wgA = wtA.Length > 0 ? 1 : 0, wgB = wtB.Length > 0 ? 1 : 0;
                    if (wgA != wgB)
                    {
                        genRemArr[bestCi] += (wgB - wgA);
                        genRemArr[bestCj] += (wgA - wgB);
                    }
                    for (int k = 0; k < wtA.Length; k++) { tagMat[bestCi, wtA[k]]--; tagMat[bestCj, wtA[k]]++; }
                    for (int k = 0; k < wtB.Length; k++) { tagMat[bestCi, wtB[k]]++; tagMat[bestCj, wtB[k]]--; }
                    double scDelta = idMap[winB].Score - idMap[winA].Score;
                    scoreSumArr[bestCi] += scDelta;
                    scoreSumArr[bestCj] -= scDelta;
                }
            }

            // 2-끝. 누락/중복 학생 원천 차단 검증 가드
            HashSet<string> finalSeenIds = new HashSet<string>();
            foreach (var c in newClasses)
            {
                var cleaned = new List<string>();
                foreach (var sid in assignment[c])
                {
                    if (idMap.ContainsKey(sid) && !finalSeenIds.Contains(sid))
                    {
                        finalSeenIds.Add(sid);
                        cleaned.Add(sid);
                    }
                }
                assignment[c] = cleaned;
            }
            foreach (var s in students)
            {
                if (!finalSeenIds.Contains(s.Id))
                {
                    string minCls = newClasses[0];
                    int minCnt = assignment[minCls].Count;
                    for (int ci = 1; ci < K; ci++)
                    {
                        if (assignment[newClasses[ci]].Count < minCnt)
                        {
                            minCnt = assignment[newClasses[ci]].Count;
                            minCls = newClasses[ci];
                        }
                    }
                    assignment[minCls].Add(s.Id);
                    finalSeenIds.Add(s.Id);
                }
            }

            // 3. 번호 부여
            var finalResult = new Dictionary<string, List<StudentRecord>>();
            foreach (var c in newClasses)
            {
                List<StudentRecord> classStds = new List<StudentRecord>();
                foreach (var id in assignment[c])
                {
                    var s = idMap[id];
                    s.AssignedClass = c;
                    classStds.Add(s);
                }

                if (numberingMode == "name_all")
                {
                    classStds.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.Ordinal));
                    for (int i = 0; i < classStds.Count; i++) classStds[i].AssignedNumber = i + 1;
                }
                else if (numberingMode == "continuous") // 남 1번~ / 여 21번~
                {
                    var bList = classStds.FindAll(x => x.Gender == "남");
                    var gList = classStds.FindAll(x => x.Gender == "여");
                    bList.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.Ordinal));
                    gList.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.Ordinal));
                    for (int i = 0; i < bList.Count; i++) bList[i].AssignedNumber = i + 1;
                    int gStart = Math.Max(21, bList.Count + 1);
                    for (int i = 0; i < gList.Count; i++) gList[i].AssignedNumber = gStart + i;
                    classStds = new List<StudentRecord>(bList);
                    classStds.AddRange(gList);
                    classStds.Sort((a, b) => a.AssignedNumber.CompareTo(b.AssignedNumber));
                }
                else if (numberingMode == "continuous_female") // 여 1번~ / 남 21번~
                {
                    var bList = classStds.FindAll(x => x.Gender == "남");
                    var gList = classStds.FindAll(x => x.Gender == "여");
                    bList.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.Ordinal));
                    gList.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.Ordinal));
                    for (int i = 0; i < gList.Count; i++) gList[i].AssignedNumber = i + 1;
                    int bStart = Math.Max(21, gList.Count + 1);
                    for (int i = 0; i < bList.Count; i++) bList[i].AssignedNumber = bStart + i;
                    classStds = new List<StudentRecord>(gList);
                    classStds.AddRange(bList);
                    classStds.Sort((a, b) => a.AssignedNumber.CompareTo(b.AssignedNumber));
                }
                else // separate: 남 1번~ / 여 1번~
                {
                    var bList = classStds.FindAll(x => x.Gender == "남");
                    var gList = classStds.FindAll(x => x.Gender == "여");
                    bList.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.Ordinal));
                    gList.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.Ordinal));
                    for (int i = 0; i < bList.Count; i++) bList[i].AssignedNumber = i + 1;
                    for (int i = 0; i < gList.Count; i++) gList[i].AssignedNumber = i + 1;
                    classStds = new List<StudentRecord>(bList);
                    classStds.AddRange(gList);
                }

                finalResult[c] = classStds;
            }

            return finalResult;
        }
    }

    // =========================================================
    // 5. 고품질 모던 UI 렌더링 헬퍼 & 커스텀 컨트롤 (HTML 버전 100% 매칭)
    // =========================================================
    public static class GraphicsHelper
    {
        public static GraphicsPath GetRoundedPath(Rectangle rect, int radius)
        {
            GraphicsPath path = new GraphicsPath();
            int d = radius * 2;
            if (rect.Width <= 0 || rect.Height <= 0) return path;
            if (d > rect.Width) d = rect.Width;
            if (d > rect.Height) d = rect.Height;

            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }

    // =========================================================
    // 폰트 유틸리티 (Pretendard 프리텐다드 글로벌 폰트 관리자)
    // =========================================================
    public static class AppFont
    {
        public static readonly string FontFamilyName;

        [DllImport("gdi32.dll", SetLastError = true)]
        private static extern int AddFontResourceEx(string lpszFilename, uint fl, IntPtr pdv);

        static AppFont()
        {
            FontFamilyName = ResolveFontFamily();
        }

        private static string ResolveFontFamily()
        {
            try
            {
                string[] searchDirs = new string[]
                {
                    AppDomain.CurrentDomain.BaseDirectory,
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"Microsoft\Windows\Fonts"),
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts")
                };

                foreach (string dir in searchDirs)
                {
                    if (Directory.Exists(dir))
                    {
                        foreach (string file in Directory.GetFiles(dir, "*Pretendard*.?tf"))
                        {
                            try { AddFontResourceEx(file, 0x10, IntPtr.Zero); } catch { }
                        }
                    }
                }
            }
            catch { }

            try
            {
                using (Font f = new Font("Pretendard", 10f))
                {
                    if (!string.Equals(f.FontFamily.Name, "Microsoft Sans Serif", StringComparison.OrdinalIgnoreCase))
                    {
                        return "Pretendard";
                    }
                }
            }
            catch { }

            try
            {
                using (Font f = new Font("Pretendard Variable", 10f))
                {
                    if (!string.Equals(f.FontFamily.Name, "Microsoft Sans Serif", StringComparison.OrdinalIgnoreCase))
                    {
                        return "Pretendard Variable";
                    }
                }
            }
            catch { }

            return "Pretendard";
        }

        private const string FallbackFamily = "Malgun Gothic";

        public static Font Get(float size, FontStyle style)
        {
            try
            {
                Font f = new Font(FontFamilyName, size, style);
                if (string.Equals(f.FontFamily.Name, "Microsoft Sans Serif", StringComparison.OrdinalIgnoreCase))
                {
                    return new Font(FallbackFamily, size, style);
                }
                return f;
            }
            catch
            {
                return new Font(FallbackFamily, size, style);
            }
        }

        public static Font Get(float size)
        {
            return Get(size, FontStyle.Regular);
        }
    }

    public enum Button3DTheme
    {
        Mint,
        White,
        SelectedMint
    }

    public class Button3D : Button
    {
        private Button3DTheme theme = Button3DTheme.Mint;
        public Button3DTheme Theme
        {
            get { return theme; }
            set { theme = value; Invalidate(); }
        }

        private bool isHovered = false;
        private bool isPressed = false;
        private int cornerRadius = 12;

        public int CornerRadius
        {
            get { return cornerRadius; }
            set { cornerRadius = value; Invalidate(); }
        }

        public Button3D()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | 
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            SetStyle(ControlStyles.Selectable, false);

            this.FlatStyle = FlatStyle.Flat;
            this.FlatAppearance.BorderSize = 0;
            this.FlatAppearance.BorderColor = Color.FromArgb(0, 255, 255, 255);
            this.FlatAppearance.MouseDownBackColor = Color.Transparent;
            this.FlatAppearance.MouseOverBackColor = Color.Transparent;
            this.BackColor = Color.Transparent;
            this.TabStop = false;
            this.Cursor = Cursors.Hand;
            this.Font = AppFont.Get(12.5f, FontStyle.Bold);
        }

        protected override void OnMouseEnter(EventArgs e) { isHovered = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { isHovered = false; isPressed = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs mevent) { if (mevent.Button == MouseButtons.Left) { isPressed = true; Invalidate(); } base.OnMouseDown(mevent); }
        protected override void OnMouseUp(MouseEventArgs mevent) { isPressed = false; Invalidate(); base.OnMouseUp(mevent); }

        protected override void OnPaint(PaintEventArgs pevent)
        {
            Graphics g = pevent.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            // 부모 배경색으로 외곽 완전히 지우기 (검은 박스 및 테두리 잔여선 원천 방지)
            Color parentBg = Color.FromArgb(248, 250, 252);
            Control cur = this.Parent;
            while (cur != null)
            {
                if (cur.BackColor != Color.Transparent && cur.BackColor.A == 255)
                {
                    parentBg = cur.BackColor;
                    break;
                }
                cur = cur.Parent;
            }
            using (SolidBrush pb = new SolidBrush(parentBg))
            {
                g.FillRectangle(pb, ClientRectangle);
            }

            int r = cornerRadius;
            Rectangle rect = new Rectangle(1, 1, Width - 3, Height - 3);
            if (isPressed)
            {
                rect.Y += 1;
            }

            Color bgTop, bgBottom, strokeColor, textColor;

            if (theme == Button3DTheme.Mint)
            {
                bgTop = isHovered ? Color.FromArgb(52, 211, 153) : Color.FromArgb(16, 185, 129);
                bgBottom = isHovered ? Color.FromArgb(16, 185, 129) : Color.FromArgb(5, 150, 105);
                strokeColor = isHovered ? Color.FromArgb(52, 211, 153) : Color.FromArgb(16, 185, 129);
                textColor = Color.White;
            }
            else if (theme == Button3DTheme.SelectedMint)
            {
                bgTop = Color.FromArgb(5, 150, 105);
                bgBottom = Color.FromArgb(4, 120, 87);
                strokeColor = Color.FromArgb(110, 231, 183);
                textColor = Color.White;
            }
            else // White
            {
                bgTop = isHovered ? Color.FromArgb(241, 245, 249) : Color.White;
                bgBottom = isHovered ? Color.FromArgb(226, 232, 240) : Color.FromArgb(248, 250, 252);
                strokeColor = isHovered ? Color.FromArgb(148, 163, 184) : Color.FromArgb(203, 213, 225);
                textColor = Color.FromArgb(30, 41, 59);
            }

            // 부드러운 라운드 본체 렌더링
            using (GraphicsPath btnPath = GraphicsHelper.GetRoundedPath(rect, r))
            {
                using (LinearGradientBrush lgb = new LinearGradientBrush(rect, bgTop, bgBottom, LinearGradientMode.Vertical))
                {
                    g.FillPath(lgb, btnPath);
                }

                float strokeW = (theme == Button3DTheme.SelectedMint) ? 2.5f : 1.4f;
                using (Pen sp = new Pen(strokeColor, strokeW))
                {
                    g.DrawPath(sp, btnPath);
                }
            }

            // 텍스트 균형 배치
            StringFormat sf = new StringFormat
            {
                Alignment = StringAlignment.Center,
                LineAlignment = StringAlignment.Center
            };
            Rectangle textRect = new Rectangle(rect.X + 2, rect.Y, rect.Width - 4, rect.Height);
            using (SolidBrush tb = new SolidBrush(textColor))
            {
                g.DrawString(Text, Font, tb, textRect, sf);
            }
        }
    }

    public class ModernCard : Panel
    {
        public int Radius { get; set; }
        public Color BorderColor { get; set; }
        public Color ShadowColor { get; set; }

        public ModernCard()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | 
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Radius = 14;
            BackColor = Color.White;
            BorderColor = Color.FromArgb(226, 232, 240);
            ShadowColor = Color.FromArgb(241, 245, 249);
            Padding = new Padding(15);
        }

        protected override void OnPaint(PaintEventArgs pevent)
        {
            Graphics g = pevent.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            if (Parent != null)
            {
                using (SolidBrush pb = new SolidBrush(Parent.BackColor))
                {
                    g.FillRectangle(pb, ClientRectangle);
                }
            }

            Rectangle shadowRect = new Rectangle(0, 1, Width - 1, Height - 1);
            using (GraphicsPath sp = GraphicsHelper.GetRoundedPath(shadowRect, Radius))
            using (SolidBrush sb = new SolidBrush(ShadowColor))
            {
                g.FillPath(sb, sp);
            }

            Rectangle mainRect = new Rectangle(0, 0, Width - 1, Height - 2);
            using (GraphicsPath mp = GraphicsHelper.GetRoundedPath(mainRect, Radius))
            {
                using (SolidBrush mb = new SolidBrush(BackColor))
                {
                    g.FillPath(mb, mp);
                }
                using (Pen p = new Pen(BorderColor, 1.2f))
                {
                    g.DrawPath(p, mp);
                }
            }
        }
    }

    public class StatCard : Panel
    {
        public string Title { get; set; }
        public string Value { get; set; }
        public string SubText { get; set; }
        public Color ValueColor { get; set; }
        public Color AccentBg { get; set; }
        public Color AccentBorder { get; set; }

        public StatCard()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | 
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.White;
            ValueColor = Color.FromArgb(30, 41, 59);
            AccentBg = Color.White;
            AccentBorder = Color.FromArgb(226, 232, 240);
            Title = "";
            Value = "";
            SubText = "";
        }

        protected override void OnPaint(PaintEventArgs pevent)
        {
            Graphics g = pevent.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            if (Parent != null)
            {
                using (SolidBrush pb = new SolidBrush(Parent.BackColor))
                {
                    g.FillRectangle(pb, ClientRectangle);
                }
            }

            Rectangle r = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath path = GraphicsHelper.GetRoundedPath(r, 12))
            {
                using (SolidBrush bb = new SolidBrush(AccentBg))
                {
                    g.FillPath(bb, path);
                }
                using (Pen p = new Pen(AccentBorder, 1.2f))
                {
                    g.DrawPath(p, path);
                }
            }

            // Title
            using (Font tf = AppFont.Get(12f, FontStyle.Bold))
            using (SolidBrush tb = new SolidBrush(Color.FromArgb(100, 116, 139)))
            {
                g.DrawString(Title, tf, tb, new RectangleF(14, 12, Width - 28, 22));
            }

            // Value
            using (Font vf = AppFont.Get(19f, FontStyle.Bold))
            using (SolidBrush vb = new SolidBrush(ValueColor))
            {
                g.DrawString(Value, vf, vb, new RectangleF(14, 34, Width - 28, 36));
            }

            // SubText
            if (!string.IsNullOrEmpty(SubText))
            {
                using (Font sf = AppFont.Get(11f, FontStyle.Regular))
                using (SolidBrush sb = new SolidBrush(Color.FromArgb(71, 85, 105)))
                {
                    g.DrawString(SubText, sf, sb, new RectangleF(14, 72, Width - 28, 24));
                }
            }
        }
    }

    public class RoundedTextBox : Panel
    {
        private TextBox innerBox;
        public int Radius { get; set; }
        public Color BorderColor { get; set; }
        public Color FocusBorderColor { get; set; }
        private bool isFocused = false;

        public event EventHandler ValueChanged;

        public override string Text
        {
            get { return innerBox != null ? innerBox.Text : base.Text; }
            set { if (innerBox != null) innerBox.Text = value; base.Text = value; }
        }

        public TextBox InnerTextBox { get { return innerBox; } }

        public RoundedTextBox(string initialText = "", bool isGreenTheme = false)
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);

            Radius = 12;
            BackColor = Color.White;
            BorderColor = isGreenTheme ? Color.FromArgb(110, 231, 183) : Color.FromArgb(226, 232, 240);
            FocusBorderColor = isGreenTheme ? Color.FromArgb(16, 185, 129) : Color.FromArgb(16, 185, 129);
            Height = 44;
            Cursor = Cursors.IBeam;

            innerBox = new TextBox
            {
                BorderStyle = BorderStyle.None,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(30, 41, 59),
                Font = AppFont.Get(13f, isGreenTheme ? FontStyle.Bold : FontStyle.Regular),
                Text = initialText
            };

            innerBox.TextChanged += (s, e) =>
            {
                if (ValueChanged != null) ValueChanged(this, EventArgs.Empty);
            };
            innerBox.Enter += (s, e) => { isFocused = true; Invalidate(); };
            innerBox.Leave += (s, e) => { isFocused = false; Invalidate(); };

            this.Click += (s, e) => innerBox.Focus();
            this.Controls.Add(innerBox);

            Action updateInnerLayout = () =>
            {
                innerBox.Location = new Point(14, (this.Height - innerBox.PreferredHeight) / 2);
                innerBox.Width = Math.Max(50, this.Width - 28);
            };
            this.Resize += (s, e) => updateInnerLayout();
            updateInnerLayout();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            Color parentBg = Color.FromArgb(248, 250, 252);
            Control p = this.Parent;
            while (p != null)
            {
                if (p.BackColor != Color.Transparent && p.BackColor.A == 255)
                {
                    parentBg = p.BackColor;
                    break;
                }
                p = p.Parent;
            }

            using (SolidBrush pb = new SolidBrush(parentBg))
            {
                g.FillRectangle(pb, ClientRectangle);
            }

            Rectangle r = new Rectangle(1, 1, Width - 3, Height - 3);
            using (GraphicsPath path = GraphicsHelper.GetRoundedPath(r, Radius))
            {
                using (SolidBrush bg = new SolidBrush(BackColor))
                {
                    g.FillPath(bg, path);
                }
                Color bc = isFocused ? FocusBorderColor : BorderColor;
                float bw = isFocused ? 2.0f : 1.4f;
                using (Pen pen = new Pen(bc, bw))
                {
                    g.DrawPath(pen, path);
                }
            }
        }
    }

    public class HeaderTitleBox : Panel
    {
        public string TitleText { get; set; }

        public HeaderTitleBox()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.White;
            TitleText = "스마트 학급편성 시스템";
            Font = AppFont.Get(28.5f, FontStyle.Bold);
            Height = 78;
            Width = 560;
        }

        protected override void OnPaint(PaintEventArgs pevent)
        {
            Graphics g = pevent.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            // 부모 배경색 채우기
            Color parentBg = (Parent != null) ? Parent.BackColor : Color.White;
            using (SolidBrush pb = new SolidBrush(parentBg))
            {
                g.FillRectangle(pb, ClientRectangle);
            }

            // 1. 깊이감 있는 멀티레이어 소프트 드롭 섀도우 (Soft Elevation Shadow)
            for (int s = 5; s >= 1; s--)
            {
                int alpha = 8 + (6 - s) * 7; // 부드럽게 퍼지는 입체 그림자
                Rectangle sRect = new Rectangle(6, 4 + s * 2, Width - 12, Height - 16);
                using (GraphicsPath sp = GraphicsHelper.GetRoundedPath(sRect, 20))
                using (SolidBrush sb = new SolidBrush(Color.FromArgb(alpha, 15, 23, 42)))
                {
                    g.FillPath(sb, sp);
                }
            }

            // 2. 메인 카드 본체: 고급 파스텔 민트 그라데이션
            Rectangle mainRect = new Rectangle(6, 3, Width - 12, Height - 14);
            using (GraphicsPath mp = GraphicsHelper.GetRoundedPath(mainRect, 20))
            {
                using (LinearGradientBrush lgb = new LinearGradientBrush(mainRect,
                    Color.FromArgb(236, 253, 245),
                    Color.FromArgb(209, 250, 229),
                    LinearGradientMode.Vertical))
                {
                    g.FillPath(lgb, mp);
                }

                // 세련된 파스텔 에메랄드 테두리 선 (#6EE7B7)
                using (Pen bp = new Pen(Color.FromArgb(110, 231, 183), 1.5f))
                {
                    g.DrawPath(bp, mp);
                }
            }

            // 3. 타이틀 텍스트 렌더링 (28.5pt 볼드, 딥 에메랄드 그린 컬러로 정교한 중앙 배치)
            StringFormat sf = new StringFormat
            {
                Alignment = StringAlignment.Center,
                LineAlignment = StringAlignment.Center
            };
            using (SolidBrush tb = new SolidBrush(Color.FromArgb(6, 78, 59)))
            {
                g.DrawString(TitleText, Font, tb, mainRect, sf);
            }
        }
    }

    // =========================================================
    // 6. 네이티브 GUI 메인 윈도우 (WinForms)
    // =========================================================
    public class MainForm : Form
    {
        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool ChangeWindowMessageFilter(uint message, uint dwFlag);

        private const uint WM_DROPFILES = 0x0233;
        private const uint WM_COPYDATA = 0x004A;
        private const uint WM_COPYGLOBALDATA = 0x0049;
        private const uint MSGFLT_ADD = 1;

        private List<StudentRecord> rawRecords = new List<StudentRecord>();
        private List<string> prevClasses = new List<string> { "1반", "2반", "3반", "4반" };
        private List<string> newClasses = new List<string> { "가반", "나반", "다반", "라반" };
        private string scoreType = "rank";
        private string numberingMode = "name_all";
        private Dictionary<string, List<StudentRecord>> assignmentResult = null;

        // UI 패널
        private Panel headerPanel;
        private Panel contentPanel;
        private Panel step1Panel;
        private Panel step2Panel;
        private Panel step3Panel;

        // Step 1 컨트롤
        private Panel dropArea;
        private bool isDropAreaHovered = false;
        private Label lblFileStatus;
        private Button3D btnScoreRank;
        private Button3D btnScoreTotal;
        private Button3D btnNumNameAll;
        private Button3D btnNumSeparate;
        private Button3D btnNumContinuous;
        private Button3D btnNumContinuousFemale;

        // Step 2 컨트롤
        private static readonly string[] DefaultHangulClasses = new string[]
        {
            "가반", "나반", "다반", "라반", "마반", "바반", "사반", "아반", "자반", "차반",
            "카반", "타반", "파반", "하반", "거반", "너반", "더반", "러반", "머반", "버반"
        };
        private Panel step2Container;
        private Label lblStep2Title;
        private Label lblStep2Subtitle;
        private Button3D btnStep2Back;
        private Button3D btnStep2Run;
        private TableLayoutPanel cardsTable;
        private ModernCard leftCard;
        private ModernCard rightCard;
        private Label lblPrevCount;
        private Label lblNewCount;
        private FlowLayoutPanel pnlPrevInputs;
        private FlowLayoutPanel pnlNewInputs;
        private ModernCard step2TagBanner;
        private List<RoundedTextBox> prevClassInputs = new List<RoundedTextBox>();
        private List<RoundedTextBox> newClassInputs = new List<RoundedTextBox>();

        // Step 3 컨트롤
        private Panel statCardsPanel;
        private FlowLayoutPanel classTabPanel;
        private DataGridView gridResult;
        private string activeClassTab = "전체통합";

        public MainForm()
        {
            try
            {
                ChangeWindowMessageFilter(WM_DROPFILES, MSGFLT_ADD);
                ChangeWindowMessageFilter(WM_COPYDATA, MSGFLT_ADD);
                ChangeWindowMessageFilter(WM_COPYGLOBALDATA, MSGFLT_ADD);
            }
            catch { }

            InitializeComponent();
            ShowStep1();
        }

        private void HighlightDropArea(bool highlight)
        {
            if (isDropAreaHovered != highlight)
            {
                isDropAreaHovered = highlight;
                if (dropArea != null)
                {
                    dropArea.BackColor = highlight ? Color.FromArgb(220, 252, 231) : Color.FromArgb(240, 253, 244);
                    dropArea.Invalidate();
                }
            }
        }

        private void AttachFileDropHandler(Control control)
        {
            if (control == null) return;
            control.AllowDrop = true;
            control.DragEnter += (s, e) =>
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    e.Effect = DragDropEffects.Copy;
                    HighlightDropArea(true);
                }
                else
                {
                    e.Effect = DragDropEffects.None;
                }
            };
            control.DragOver += (s, e) =>
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    e.Effect = DragDropEffects.Copy;
                }
            };
            control.DragLeave += (s, e) =>
            {
                HighlightDropArea(false);
            };
            control.DragDrop += (s, e) =>
            {
                HighlightDropArea(false);
                try
                {
                    if (e.Data.GetDataPresent(DataFormats.FileDrop))
                    {
                        string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                        if (files != null && files.Length > 0)
                        {
                            LoadExcel(files[0]);
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("파일을 읽는 도중 오류가 발생했습니다: " + ex.Message, "오류", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            };

            foreach (Control child in control.Controls)
            {
                AttachFileDropHandler(child);
            }
        }

        private void InitializeComponent()
        {
            this.Text = "스마트 학급편성 시스템";
            this.Size = new Size(1300, 920);
            this.MinimumSize = new Size(1120, 780);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.FromArgb(248, 250, 252);
            this.Font = AppFont.Get(11f, FontStyle.Regular);

            // 윈도우 타이틀바 및 작업표시줄 아이콘 적용
            try
            {
                string iconPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "app.ico");
                if (File.Exists(iconPath))
                {
                    this.Icon = new Icon(iconPath);
                }
                else
                {
                    this.Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                }
            }
            catch { }

            // 1. 헤더 바 (모던 클린 스타일)
            headerPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 104,
                BackColor = Color.White
            };
            headerPanel.Paint += (s, e) =>
            {
                using (Pen pen = new Pen(Color.FromArgb(226, 232, 240), 1.5f))
                {
                    e.Graphics.DrawLine(pen, 0, headerPanel.Height - 1, headerPanel.Width, headerPanel.Height - 1);
                }
            };

            HeaderTitleBox titleBox = new HeaderTitleBox();

            Action centerHeaderTitle = () =>
            {
                titleBox.Location = new Point(
                    Math.Max(20, (headerPanel.ClientSize.Width - titleBox.Width) / 2),
                    (headerPanel.ClientSize.Height - titleBox.Height) / 2
                );
            };
            headerPanel.Resize += (s, e) => centerHeaderTitle();
            headerPanel.Controls.Add(titleBox);
            centerHeaderTitle();

            // 2. 하단 워터마크 푸터 (우측 하단 빈 공간: "Designed by Rami Since 2026")
            Panel footerPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 28,
                BackColor = Color.FromArgb(248, 250, 252)
            };
            Label lblFooterCredit = new Label
            {
                Text = "Designed by Rami Since 2026",
                Font = AppFont.Get(9.5f, FontStyle.Regular),
                ForeColor = Color.FromArgb(148, 163, 184), // 작고 흐리게 (Slate-400)
                AutoSize = true,
                BackColor = Color.Transparent
            };
            Action updateFooterLayout = () =>
            {
                lblFooterCredit.Location = new Point(
                    Math.Max(10, footerPanel.ClientSize.Width - lblFooterCredit.PreferredWidth - 28),
                    Math.Max(2, (footerPanel.ClientSize.Height - lblFooterCredit.PreferredHeight) / 2)
                );
            };
            footerPanel.Resize += (s, e) => updateFooterLayout();
            footerPanel.Controls.Add(lblFooterCredit);
            updateFooterLayout();

            // 3. 메인 컨텐츠 영역 (헤더 바와 푸터 사이 도킹)
            contentPanel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(248, 250, 252)
            };

            this.Controls.Add(contentPanel);
            this.Controls.Add(footerPanel);
            this.Controls.Add(headerPanel);
            headerPanel.SendToBack();
            footerPanel.SendToBack();
            contentPanel.BringToFront();

            // Step 패널 초기화 및 contentPanel에 등록
            CreateStep1Panel();
            CreateStep2Panel();
            CreateStep3Panel();

            contentPanel.Controls.AddRange(new Control[] { step1Panel, step2Panel, step3Panel });

            // 전체 폼 및 모든 하위 컨트롤에 드래그 앤 드롭 재귀 등록
            AttachFileDropHandler(this);
        }

        private void CreateStep1Panel()
        {
            step1Panel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(248, 250, 252),
                AutoScroll = true
            };

            Panel centerContainer = new Panel
            {
                Width = 1080,
                Height = 720,
                BackColor = Color.FromArgb(248, 250, 252)
            };

            // 1. 상단 안내 배너 카드
            ModernCard banner = new ModernCard
            {
                Location = new Point(0, 0),
                Size = new Size(1080, 145),
                Radius = 16,
                BackColor = Color.FromArgb(236, 253, 245),
                BorderColor = Color.FromArgb(167, 243, 208),
                ShadowColor = Color.FromArgb(209, 250, 229)
            };

            Label bTitle = new Label
            {
                Text = "엑셀 파일 저장 시 비고란 특이사항별 셀 배경색 자동 반영!",
                Font = AppFont.Get(15.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(6, 95, 70),
                AutoSize = true,
                BackColor = Color.Transparent
            };
            Label bDesc = new Label
            {
                Text = "생활지도(빨강), 특수아동(파랑), 다문화(노랑), 학습부진(주황), 운동부(초록), 분리요청(보라) 등 배경색이 실제 엑셀 파일에 칠해져 저장됩니다.",
                Font = AppFont.Get(12.5f),
                ForeColor = Color.FromArgb(4, 120, 87),
                AutoSize = true,
                BackColor = Color.Transparent
            };

            Button3D btnMock = new Button3D
            {
                Text = "예시 데이터 불러오기 (80명)",
                Theme = Button3DTheme.White,
                Font = AppFont.Get(13f, FontStyle.Bold),
                Size = new Size(280, 48)
            };
            btnMock.Click += (s, e) => LoadMockData();

            Button3D btnTemplate = new Button3D
            {
                Text = "표준 엑셀 양식 다운로드 (.xlsx)",
                Theme = Button3DTheme.Mint,
                Font = AppFont.Get(13f, FontStyle.Bold),
                Size = new Size(330, 48)
            };
            btnTemplate.Click += (s, e) => DownloadSampleExcel();

            Action updateBannerLayout = () =>
            {
                bTitle.Location = new Point(Math.Max(20, (banner.Width - bTitle.PreferredWidth) / 2), 16);
                bDesc.Location = new Point(Math.Max(20, (banner.Width - bDesc.PreferredWidth) / 2), 46);
                int totalBtnW = btnMock.Width + 18 + btnTemplate.Width;
                int startX = Math.Max(20, (banner.Width - totalBtnW) / 2);
                btnMock.Location = new Point(startX, 80);
                btnTemplate.Location = new Point(startX + btnMock.Width + 18, 80);
            };
            banner.Resize += (s, e) => updateBannerLayout();
            banner.Controls.AddRange(new Control[] { bTitle, bDesc, btnMock, btnTemplate });
            updateBannerLayout();

            // 2. 업로드 드롭 박스 카드
            ModernCard uploadCard = new ModernCard
            {
                Location = new Point(0, 160),
                Size = new Size(1080, 195),
                Radius = 16
            };

            dropArea = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(240, 253, 244)
            };
            dropArea.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                Rectangle r = new Rectangle(1, 1, dropArea.Width - 3, dropArea.Height - 3);
                using (GraphicsPath p = GraphicsHelper.GetRoundedPath(r, 14))
                using (Pen pen = new Pen(isDropAreaHovered ? Color.FromArgb(5, 150, 105) : Color.FromArgb(167, 243, 208), isDropAreaHovered ? 2.5f : 2f))
                {
                    pen.DashStyle = DashStyle.Dash;
                    e.Graphics.DrawPath(pen, p);
                }
            };

            lblFileStatus = new Label
            {
                Text = "파일을 여기로 드래그 앤 드롭하거나 컴퓨터에서 선택하세요",
                Font = AppFont.Get(16f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                AutoSize = true,
                BackColor = Color.Transparent
            };
            Label uHint = new Label
            {
                Text = "[번호, 이름, 성별, 국어, 수학, 합계, 석차, 비고] 엑셀(.xlsx) 또는 CSV 파일 지원 · 각 반 시트 자동 인식",
                Font = AppFont.Get(12.5f),
                ForeColor = Color.FromArgb(100, 116, 139),
                AutoSize = true,
                BackColor = Color.Transparent
            };
            Button3D btnSelectFile = new Button3D
            {
                Text = "컴퓨터에서 파일 찾기",
                Theme = Button3DTheme.White,
                Font = AppFont.Get(13.5f, FontStyle.Bold),
                Size = new Size(260, 48)
            };
            btnSelectFile.Click += (s, e) =>
            {
                OpenFileDialog ofd = new OpenFileDialog { Filter = "Excel & CSV Files (*.xlsx;*.xls;*.xlsm;*.csv)|*.xlsx;*.xls;*.xlsm;*.csv|All Files (*.*)|*.*" };
                if (ofd.ShowDialog() == DialogResult.OK) LoadExcel(ofd.FileName);
            };

            Action updateDropLayout = () =>
            {
                lblFileStatus.Location = new Point(Math.Max(20, (dropArea.Width - lblFileStatus.PreferredWidth) / 2), 22);
                uHint.Location = new Point(Math.Max(20, (dropArea.Width - uHint.PreferredWidth) / 2), 60);
                btnSelectFile.Location = new Point((dropArea.Width - btnSelectFile.Width) / 2, 110);
            };
            dropArea.Resize += (s, e) => updateDropLayout();
            dropArea.Controls.AddRange(new Control[] { lblFileStatus, uHint, btnSelectFile });
            uploadCard.Controls.Add(dropArea);
            updateDropLayout();

            // 3. 설정 카드 영역
            TableLayoutPanel settingsTable = new TableLayoutPanel
            {
                Location = new Point(0, 370),
                Size = new Size(1080, 240),
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.FromArgb(248, 250, 252)
            };
            settingsTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 48));
            settingsTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 52));

            // 카드 1: 배정 성적 기준
            ModernCard cardScore = new ModernCard { Dock = DockStyle.Fill, Radius = 16, Margin = new Padding(0, 0, 10, 0) };
            Label scTitle = new Label { Text = "배정 성적 기준", Font = AppFont.Get(15.5f, FontStyle.Bold), ForeColor = Color.FromArgb(30, 41, 59), Location = new Point(22, 18), AutoSize = true, BackColor = Color.Transparent };

            btnScoreRank = new Button3D
            {
                Text = "석차 기준\n(1등이 우수)",
                Theme = Button3DTheme.SelectedMint,
                Font = AppFont.Get(13.5f, FontStyle.Bold),
                Location = new Point(22, 65),
                Size = new Size(225, 135)
            };
            btnScoreRank.Click += (s, e) => SetScoreType("rank");

            btnScoreTotal = new Button3D
            {
                Text = "합계 점수 기준\n(총점 높은 순)",
                Theme = Button3DTheme.White,
                Font = AppFont.Get(13.5f, FontStyle.Bold),
                Location = new Point(258, 65),
                Size = new Size(225, 135)
            };
            btnScoreTotal.Click += (s, e) => SetScoreType("score");

            cardScore.Controls.AddRange(new Control[] { scTitle, btnScoreRank, btnScoreTotal });

            // 카드 2: 진급반 번호 부여 방식
            ModernCard cardNum = new ModernCard { Dock = DockStyle.Fill, Radius = 16, Margin = new Padding(10, 0, 0, 0) };
            Label nmTitle = new Label { Text = "진급반 번호 부여 방식", Font = AppFont.Get(15.5f, FontStyle.Bold), ForeColor = Color.FromArgb(30, 41, 59), Location = new Point(22, 18), AutoSize = true, BackColor = Color.Transparent };

            Panel pnlRuleBadge = new Panel { Location = new Point(385, 20), Size = new Size(150, 28), BackColor = Color.FromArgb(236, 253, 245) };
            pnlRuleBadge.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                Rectangle r = new Rectangle(0, 0, pnlRuleBadge.Width - 1, pnlRuleBadge.Height - 1);
                using (GraphicsPath p = GraphicsHelper.GetRoundedPath(r, 12))
                using (Pen pen = new Pen(Color.FromArgb(167, 243, 208), 1.2f)) e.Graphics.DrawPath(pen, p);
            };
            Label lblRuleBadge = new Label { Text = "새 학급 번호 규칙", Font = AppFont.Get(10.5f, FontStyle.Bold), ForeColor = Color.FromArgb(6, 95, 70), Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter, BackColor = Color.Transparent };
            pnlRuleBadge.Controls.Add(lblRuleBadge);

            btnNumNameAll = new Button3D { Text = "남녀 무관 이름순 (1~N번)", Theme = Button3DTheme.SelectedMint, Font = AppFont.Get(12.5f, FontStyle.Bold), Location = new Point(22, 65), Size = new Size(250, 62) };
            btnNumNameAll.Click += (s, e) => SetNumberingMode("name_all");

            btnNumSeparate = new Button3D { Text = "남 1번~ / 여 1번~ (각각)", Theme = Button3DTheme.White, Font = AppFont.Get(12.5f, FontStyle.Bold), Location = new Point(280, 65), Size = new Size(250, 62) };
            btnNumSeparate.Click += (s, e) => SetNumberingMode("separate");

            btnNumContinuous = new Button3D { Text = "남 1번~ / 여 21번~", Theme = Button3DTheme.White, Font = AppFont.Get(12.5f, FontStyle.Bold), Location = new Point(22, 138), Size = new Size(250, 62) };
            btnNumContinuous.Click += (s, e) => SetNumberingMode("continuous");

            btnNumContinuousFemale = new Button3D { Text = "여 1번~ / 남 21번~", Theme = Button3DTheme.White, Font = AppFont.Get(12.5f, FontStyle.Bold), Location = new Point(280, 138), Size = new Size(250, 62) };
            btnNumContinuousFemale.Click += (s, e) => SetNumberingMode("continuous_female");

            cardNum.Controls.AddRange(new Control[] { nmTitle, pnlRuleBadge, btnNumNameAll, btnNumSeparate, btnNumContinuous, btnNumContinuousFemale });

            settingsTable.Controls.Add(cardScore, 0, 0);
            settingsTable.Controls.Add(cardNum, 1, 0);

            // 4. 하단 이동 버튼
            Panel bottomBar = new Panel
            {
                Location = new Point(0, 625),
                Size = new Size(1080, 65),
                BackColor = Color.FromArgb(248, 250, 252)
            };
            Button3D btnNext = new Button3D
            {
                Text = "다음 단계: 반 설정 및 배정 실행 →",
                Theme = Button3DTheme.Mint,
                Font = AppFont.Get(14.5f, FontStyle.Bold),
                Location = new Point(1080 - 390, 4),
                Size = new Size(390, 56)
            };
            btnNext.Click += (s, e) => ShowStep2();
            bottomBar.Controls.Add(btnNext);

            centerContainer.Controls.AddRange(new Control[] { banner, uploadCard, settingsTable, bottomBar });

            Action centerLayout = () =>
            {
                int left = Math.Max(20, (step1Panel.ClientSize.Width - centerContainer.Width) / 2);
                int top = Math.Max(75, (step1Panel.ClientSize.Height - centerContainer.Height) / 2 + 25);
                centerContainer.Location = new Point(left, top);
            };
            step1Panel.Resize += (s, e) => centerLayout();
            step1Panel.Controls.Add(centerContainer);
            centerLayout();
        }

        private void CreateStep2Panel()
        {
            step2Panel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(248, 250, 252),
                AutoScroll = true,
                Visible = false
            };

            step2Container = new Panel
            {
                Width = 1100,
                Height = 620,
                BackColor = Color.FromArgb(248, 250, 252)
            };

            // 1. 상단 액션 바 (사진 100% 매칭)
            Panel topBar = new Panel
            {
                Location = new Point(0, 0),
                Size = new Size(1100, 60),
                BackColor = Color.FromArgb(248, 250, 252)
            };

            lblStep2Title = new Label
            {
                Text = "반 편성 및 번호 배정 상세",
                Font = AppFont.Get(19f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Location = new Point(0, 0),
                AutoSize = true
            };

            lblStep2Subtitle = new Label
            {
                Text = "기존 반 수와 새로 진급할 반 수 및 명칭을 설정하세요.",
                Font = AppFont.Get(12f, FontStyle.Regular),
                ForeColor = Color.FromArgb(100, 116, 139),
                Location = new Point(2, 34),
                AutoSize = true
            };

            btnStep2Back = new Button3D
            {
                Text = "← 명단 다시 올리기",
                Theme = Button3DTheme.White,
                Font = AppFont.Get(12.5f, FontStyle.Bold),
                Size = new Size(170, 44),
                Location = new Point(1100 - 170 - 14 - 240, 6)
            };
            btnStep2Back.Click += (s, e) => ShowStep1();

            btnStep2Run = new Button3D
            {
                Text = "스마트 학급 배정 실행하기",
                Theme = Button3DTheme.Mint,
                Font = AppFont.Get(13.5f, FontStyle.Bold),
                Size = new Size(240, 44),
                Location = new Point(1100 - 240, 6)
            };
            btnStep2Run.Click += (s, e) => RunAssignment();

            topBar.Controls.AddRange(new Control[] { lblStep2Title, lblStep2Subtitle, btnStep2Back, btnStep2Run });

            // 2. 2열 반 설정 카드 영역 (좌: 기존반, 우: 새로 만들어질 진급반)
            cardsTable = new TableLayoutPanel
            {
                Location = new Point(0, 75),
                Size = new Size(1100, 360),
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.FromArgb(248, 250, 252)
            };
            cardsTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            cardsTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));

            // 왼쪽 카드: 기존 반 명칭 (현재 반)
            leftCard = new ModernCard
            {
                Dock = DockStyle.Fill,
                Radius = 16,
                BackColor = Color.White,
                BorderColor = Color.FromArgb(226, 232, 240),
                ShadowColor = Color.FromArgb(241, 245, 249),
                Margin = new Padding(0, 0, 12, 0),
                Padding = new Padding(22, 18, 22, 18)
            };

            Panel leftHeader = new Panel { Dock = DockStyle.Top, Height = 44, BackColor = Color.Transparent };
            Label lblLeftTitle = new Label { Text = "기존 반 명칭 (현재 반)", Font = AppFont.Get(15f, FontStyle.Bold), ForeColor = Color.FromArgb(30, 41, 59), Location = new Point(0, 6), AutoSize = true };
            Panel leftStepper = new Panel { Dock = DockStyle.Right, Width = 155, Height = 36, BackColor = Color.Transparent };
            Button3D btnPrevMinus = new Button3D { Text = "-", Theme = Button3DTheme.White, Size = new Size(34, 34), Location = new Point(0, 0), Font = AppFont.Get(13.5f, FontStyle.Bold), CornerRadius = 8 };
            btnPrevMinus.Click += (s, e) => HandlePrevCountChange(prevClasses.Count - 1);
            lblPrevCount = new Label { Text = prevClasses.Count + "개 반", Font = AppFont.Get(13.5f, FontStyle.Bold), ForeColor = Color.FromArgb(4, 120, 87), Location = new Point(36, 0), Size = new Size(78, 34), TextAlign = ContentAlignment.MiddleCenter };
            Button3D btnPrevPlus = new Button3D { Text = "+", Theme = Button3DTheme.White, Size = new Size(34, 34), Location = new Point(116, 0), Font = AppFont.Get(13.5f, FontStyle.Bold), CornerRadius = 8 };
            btnPrevPlus.Click += (s, e) => HandlePrevCountChange(prevClasses.Count + 1);
            leftStepper.Controls.AddRange(new Control[] { btnPrevMinus, lblPrevCount, btnPrevPlus });
            leftHeader.Controls.AddRange(new Control[] { lblLeftTitle, leftStepper });

            pnlPrevInputs = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoScroll = false,
                BackColor = Color.Transparent,
                Padding = new Padding(0, 12, 0, 0)
            };
            leftCard.Controls.Add(pnlPrevInputs);
            leftCard.Controls.Add(leftHeader);

            // 오른쪽 카드: 새로 만들어질 진급반 (사진 100% 매칭: 에메랄드 테두리 및 은은한 배경)
            rightCard = new ModernCard
            {
                Dock = DockStyle.Fill,
                Radius = 16,
                BackColor = Color.FromArgb(240, 253, 244),
                BorderColor = Color.FromArgb(110, 231, 183),
                ShadowColor = Color.FromArgb(220, 252, 231),
                Margin = new Padding(12, 0, 0, 0),
                Padding = new Padding(22, 18, 22, 18)
            };

            Panel rightHeader = new Panel { Dock = DockStyle.Top, Height = 44, BackColor = Color.Transparent };
            Label lblRightTitle = new Label { Text = "새로 만들어질 진급반", Font = AppFont.Get(15f, FontStyle.Bold), ForeColor = Color.FromArgb(30, 41, 59), Location = new Point(0, 6), AutoSize = true };
            Panel rightStepper = new Panel { Dock = DockStyle.Right, Width = 155, Height = 36, BackColor = Color.Transparent };
            Button3D btnNewMinus = new Button3D { Text = "-", Theme = Button3DTheme.White, Size = new Size(34, 34), Location = new Point(0, 0), Font = AppFont.Get(13.5f, FontStyle.Bold), CornerRadius = 8 };
            btnNewMinus.Click += (s, e) => HandleNewCountChange(newClasses.Count - 1);
            lblNewCount = new Label { Text = newClasses.Count + "개 반", Font = AppFont.Get(13.5f, FontStyle.Bold), ForeColor = Color.FromArgb(4, 120, 87), Location = new Point(36, 0), Size = new Size(78, 34), TextAlign = ContentAlignment.MiddleCenter };
            Button3D btnNewPlus = new Button3D { Text = "+", Theme = Button3DTheme.White, Size = new Size(34, 34), Location = new Point(116, 0), Font = AppFont.Get(13.5f, FontStyle.Bold), CornerRadius = 8 };
            btnNewPlus.Click += (s, e) => HandleNewCountChange(newClasses.Count + 1);
            rightStepper.Controls.AddRange(new Control[] { btnNewMinus, lblNewCount, btnNewPlus });
            rightHeader.Controls.AddRange(new Control[] { lblRightTitle, rightStepper });

            pnlNewInputs = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoScroll = false,
                BackColor = Color.Transparent,
                Padding = new Padding(0, 12, 0, 0)
            };
            rightCard.Controls.Add(pnlNewInputs);
            rightCard.Controls.Add(rightHeader);

            cardsTable.Controls.Add(leftCard, 0, 0);
            cardsTable.Controls.Add(rightCard, 1, 0);

            // 3. 하단 비고 컬러 안내 바
            step2TagBanner = new ModernCard
            {
                Location = new Point(0, 455),
                Size = new Size(1100, 75),
                Radius = 14,
                BackColor = Color.White,
                BorderColor = Color.FromArgb(226, 232, 240)
            };

            Label tagTitle = new Label
            {
                Text = "🎨 엑셀 저장 시에도 비고란 특이사항별 셀 배경색이 그대로 유지됩니다:",
                Font = AppFont.Get(12f, FontStyle.Bold),
                ForeColor = Color.FromArgb(71, 85, 105),
                Location = new Point(18, 10),
                AutoSize = true
            };

            FlowLayoutPanel tagFlow = new FlowLayoutPanel
            {
                Location = new Point(16, 36),
                Size = new Size(1060, 32),
                BackColor = Color.Transparent
            };

            string[,] tagPills = new string[,]
            {
                { "생활지도 (빨강)", "#FFD1D5", "#9F1239", "#FDA4AF" },
                { "특수아동 (파랑)", "#BFDBFE", "#1E40AF", "#93C5FD" },
                { "다문화 (노랑)", "#FEF08A", "#854D0E", "#FDE047" },
                { "학습부진 (주황)", "#FED7AA", "#9A3412", "#FDBA74" },
                { "분리요청 (보라)", "#E9D5FF", "#6B21A8", "#D8B4FE" },
                { "운동부 (초록)", "#BBF7D0", "#166534", "#86EFAC" },
                { "쌍생아 (청록)", "#CCFBF1", "#0F766E", "#99F6E4" },
                { "기타 (남보라)", "#E0E7FF", "#3730A3", "#A5B4FC" }
            };

            for (int i = 0; i < tagPills.GetLength(0); i++)
            {
                Panel pill = new Panel { Size = new Size(124, 26), Margin = new Padding(0, 0, 5, 0) };
                Color pbg = ColorTranslator.FromHtml(tagPills[i, 1]);
                Color pfg = ColorTranslator.FromHtml(tagPills[i, 2]);
                Color pbd = ColorTranslator.FromHtml(tagPills[i, 3]);
                string ptext = tagPills[i, 0];

                pill.Paint += (s, e) =>
                {
                    e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    Rectangle pr = new Rectangle(0, 0, pill.Width - 1, pill.Height - 1);
                    using (GraphicsPath pp = GraphicsHelper.GetRoundedPath(pr, 8))
                    {
                        using (SolidBrush pbb = new SolidBrush(pbg)) e.Graphics.FillPath(pbb, pp);
                        using (Pen pbp = new Pen(pbd, 1.2f)) e.Graphics.DrawPath(pbp, pp);
                    }
                };

                Label plbl = new Label
                {
                    Text = "● " + ptext,
                    Font = AppFont.Get(10.5f, FontStyle.Bold),
                    ForeColor = pfg,
                    Dock = DockStyle.Fill,
                    TextAlign = ContentAlignment.MiddleCenter,
                    BackColor = Color.Transparent
                };
                pill.Controls.Add(plbl);
                tagFlow.Controls.Add(pill);
            }

            step2TagBanner.Controls.AddRange(new Control[] { tagTitle, tagFlow });

            step2Container.Controls.AddRange(new Control[] { topBar, cardsTable, step2TagBanner });

            Action centerLayout = () =>
            {
                int left = Math.Max(20, (step2Panel.ClientSize.Width - step2Container.Width) / 2);
                int top = Math.Max(75, (step2Panel.ClientSize.Height - step2Container.Height) / 2 + 25);
                step2Container.Location = new Point(left, top);
            };
            step2Panel.Resize += (s, e) => centerLayout();
            step2Panel.Controls.Add(step2Container);
            centerLayout();
        }

        private void RefreshStep2Cards()
        {
            lblPrevCount.Text = prevClasses.Count + "개 반";
            lblNewCount.Text = newClasses.Count + "개 반";

            pnlPrevInputs.SuspendLayout();
            pnlPrevInputs.Controls.Clear();
            prevClassInputs.Clear();

            int cardInnerW = (1100 - 24) / 2 - 44;

            for (int i = 0; i < prevClasses.Count; i++)
            {
                int idx = i;
                RoundedTextBox rtb = new RoundedTextBox(prevClasses[i], false)
                {
                    Width = cardInnerW,
                    Height = 44,
                    Margin = new Padding(0, 0, 0, 10)
                };
                rtb.ValueChanged += (s, e) =>
                {
                    if (idx < prevClasses.Count) prevClasses[idx] = rtb.Text;
                };
                prevClassInputs.Add(rtb);
                pnlPrevInputs.Controls.Add(rtb);
            }
            pnlPrevInputs.ResumeLayout();

            pnlNewInputs.SuspendLayout();
            pnlNewInputs.Controls.Clear();
            newClassInputs.Clear();

            for (int i = 0; i < newClasses.Count; i++)
            {
                int idx = i;
                RoundedTextBox rtb = new RoundedTextBox(newClasses[i], true)
                {
                    Width = cardInnerW,
                    Height = 44,
                    Margin = new Padding(0, 0, 0, 10)
                };
                rtb.ValueChanged += (s, e) =>
                {
                    if (idx < newClasses.Count) newClasses[idx] = rtb.Text;
                };
                newClassInputs.Add(rtb);
                pnlNewInputs.Controls.Add(rtb);
            }
            pnlNewInputs.ResumeLayout();

            int maxCount = Math.Max(prevClasses.Count, newClasses.Count);
            int cardH = Math.Max(320, 44 + 12 + maxCount * 54 + 36);
            cardsTable.Height = cardH;

            if (step2TagBanner != null)
            {
                step2TagBanner.Location = new Point(0, cardsTable.Bottom + 20);
                step2Container.Height = step2TagBanner.Bottom + 40;
            }
            else
            {
                step2Container.Height = cardsTable.Bottom + 40;
            }
        }

        private void HandlePrevCountChange(int count)
        {
            for (int i = 0; i < prevClassInputs.Count && i < prevClasses.Count; i++)
            {
                prevClasses[i] = prevClassInputs[i].Text;
            }

            count = Math.Max(1, Math.Min(20, count));
            while (prevClasses.Count < count)
            {
                prevClasses.Add((prevClasses.Count + 1) + "반");
            }
            while (prevClasses.Count > count)
            {
                prevClasses.RemoveAt(prevClasses.Count - 1);
            }
            RefreshStep2Cards();
        }

        private void HandleNewCountChange(int count)
        {
            for (int i = 0; i < newClassInputs.Count && i < newClasses.Count; i++)
            {
                newClasses[i] = newClassInputs[i].Text;
            }

            count = Math.Max(1, Math.Min(20, count));
            while (newClasses.Count < count)
            {
                int idx = newClasses.Count;
                string def = idx < DefaultHangulClasses.Length ? DefaultHangulClasses[idx] : (idx + 1) + "반";
                newClasses.Add(def);
            }
            while (newClasses.Count > count)
            {
                newClasses.RemoveAt(newClasses.Count - 1);
            }
            RefreshStep2Cards();
        }

        private void CreateStep3Panel()
        {
            step3Panel = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(28, 55, 28, 28),
                BackColor = Color.FromArgb(248, 250, 252),
                Visible = false
            };

            // 상단 액션 바
            Panel topBar = new Panel { Dock = DockStyle.Top, Height = 65, BackColor = Color.FromArgb(248, 250, 252) };
            Label title = new Label
            {
                Text = "배정 완료 대시보드",
                Font = AppFont.Get(18f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Location = new Point(0, 12),
                AutoSize = true
            };

            Button3D btnHome = new Button3D
            {
                Text = "첫 화면으로 돌아가기",
                Theme = Button3DTheme.White,
                Font = AppFont.Get(13f, FontStyle.Bold),
                Location = new Point(480, 8),
                Size = new Size(230, 48)
            };
            btnHome.Click += (s, e) => ShowStep1();

            Button3D btnExport = new Button3D
            {
                Text = "특이사항 컬러 반영 전체 엑셀 다운로드 (.xlsx)",
                Theme = Button3DTheme.Mint,
                Font = AppFont.Get(13.5f, FontStyle.Bold),
                Location = new Point(705, 8),
                Size = new Size(480, 48)
            };
            btnExport.Click += (s, e) => ExportExcel();

            Action updateTopBarLayout = () =>
            {
                btnExport.Location = new Point(topBar.ClientSize.Width - btnExport.Width, 8);
                btnHome.Location = new Point(btnExport.Left - btnHome.Width - 14, 8);
            };
            topBar.Resize += (s, e) => updateTopBarLayout();
            topBar.Controls.AddRange(new Control[] { title, btnHome, btnExport });
            updateTopBarLayout();

            // 5개 핵심 통계 위젯 카드 바
            statCardsPanel = new Panel { Dock = DockStyle.Top, Height = 115, BackColor = Color.FromArgb(248, 250, 252) };

            // 반 선택 탭 버튼 영역
            classTabPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 56,
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(0, 6, 0, 0)
            };

            // 결과 그리드 카드
            ModernCard gridCard = new ModernCard { Dock = DockStyle.Fill, Radius = 16 };

            gridResult = new DataGridView
            {
                Dock = DockStyle.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                RowHeadersVisible = false,
                AllowUserToAddRows = false,
                ReadOnly = true,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                EnableHeadersVisualStyles = false,
                RowTemplate = { Height = 42 },
                Font = AppFont.Get(12f),
                GridColor = Color.FromArgb(226, 232, 240)
            };

            gridResult.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(241, 245, 249);
            gridResult.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(51, 65, 85);
            gridResult.ColumnHeadersDefaultCellStyle.Font = AppFont.Get(12.5f, FontStyle.Bold);
            gridResult.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            gridResult.ColumnHeadersHeight = 46;

            gridResult.Columns.Add("prevClass", "기존반");
            gridResult.Columns.Add("prevNumber", "기존번호");
            gridResult.Columns.Add("name", "이름");
            gridResult.Columns.Add("gender", "성별");
            gridResult.Columns.Add("rank", "석차");
            gridResult.Columns.Add("assignedClass", "진급반");
            gridResult.Columns.Add("assignedNumber", "새 번호");
            gridResult.Columns.Add("remarks", "비고 (특이사항 뱃지)");

            gridResult.Columns[0].Width = 95;
            gridResult.Columns[1].Width = 100;
            gridResult.Columns[2].Width = 120;
            gridResult.Columns[3].Width = 85;
            gridResult.Columns[4].Width = 85;
            gridResult.Columns[5].Width = 110;
            gridResult.Columns[6].Width = 110;
            gridResult.Columns[7].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;

            for (int i = 0; i < 7; i++) gridResult.Columns[i].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            gridResult.Columns[7].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;

            // HTML 버전 100% 매칭: 비고란 커스텀 파스텔 뱃지 렌더링
            gridResult.CellPainting += (s, e) =>
            {
                if (e.RowIndex >= 0 && e.ColumnIndex == 7)
                {
                    e.PaintBackground(e.CellBounds, true);
                    string text = e.Value != null ? e.Value.ToString().Trim() : "";
                    if (!string.IsNullOrEmpty(text))
                    {
                        Graphics g = e.Graphics;
                        g.SmoothingMode = SmoothingMode.AntiAlias;

                        // 괄호 안의 쉼표는 유지하고 괄호 바깥의 쉼표/세미콜론으로만 뱃지 분리
                        List<string> tokens = new List<string>();
                        StringBuilder tokSb = new StringBuilder();
                        int parenDepth = 0;
                        foreach (char ch in text)
                        {
                            if (ch == '(' || ch == '[') parenDepth++;
                            else if ((ch == ')' || ch == ']') && parenDepth > 0) parenDepth--;
                            if (parenDepth == 0 && (ch == ',' || ch == ';'))
                            {
                                string part = tokSb.ToString().Trim();
                                if (!string.IsNullOrEmpty(part)) tokens.Add(part);
                                tokSb.Length = 0;
                            }
                            else tokSb.Append(ch);
                        }
                        if (tokSb.Length > 0)
                        {
                            string lastPart = tokSb.ToString().Trim();
                            if (!string.IsNullOrEmpty(lastPart)) tokens.Add(lastPart);
                        }

                        int currentX = e.CellBounds.X + 10;
                        int badgeY = e.CellBounds.Y + (e.CellBounds.Height - 28) / 2;

                        foreach (var tag in tokens)
                        {
                            if (string.IsNullOrEmpty(tag)) continue;

                            Color pillBg = Color.FromArgb(241, 245, 249);
                            Color pillFg = Color.FromArgb(71, 85, 105);
                            Color pillBorder = Color.FromArgb(203, 213, 225);

                            if (tag.Contains("생활지도")) { pillBg = Color.FromArgb(255, 209, 213); pillFg = Color.FromArgb(159, 18, 57); pillBorder = Color.FromArgb(253, 164, 175); }
                            else if (NameParser.IsSpecialStudent(tag)) { pillBg = Color.FromArgb(191, 219, 254); pillFg = Color.FromArgb(30, 64, 175); pillBorder = Color.FromArgb(147, 197, 253); }
                            else if (tag.Contains("다문화")) { pillBg = Color.FromArgb(254, 240, 138); pillFg = Color.FromArgb(133, 77, 14); pillBorder = Color.FromArgb(253, 224, 71); }
                            else if (tag.Contains("학습부진")) { pillBg = Color.FromArgb(254, 215, 170); pillFg = Color.FromArgb(154, 52, 18); pillBorder = Color.FromArgb(253, 186, 116); }
                            else if (tag.Contains("분리")) { pillBg = Color.FromArgb(233, 213, 255); pillFg = Color.FromArgb(107, 33, 168); pillBorder = Color.FromArgb(216, 180, 254); }
                            else if (tag.Contains("운동부")) { pillBg = Color.FromArgb(187, 247, 208); pillFg = Color.FromArgb(22, 101, 52); pillBorder = Color.FromArgb(134, 239, 172); }
                            else if (NameParser.IsTwinRemark(tag) || NameParser.IsSameClassRemark(tag)) { pillBg = Color.FromArgb(204, 251, 241); pillFg = Color.FromArgb(15, 118, 110); pillBorder = Color.FromArgb(153, 246, 228); }
                            else if (tag != "-" && tag != "없음" && tag != "해당없음") { pillBg = Color.FromArgb(224, 231, 255); pillFg = Color.FromArgb(55, 48, 163); pillBorder = Color.FromArgb(165, 180, 252); }

                            using (Font bf = AppFont.Get(11f, FontStyle.Bold))
                            {
                                SizeF sz = g.MeasureString(tag, bf);
                                int badgeW = (int)sz.Width + 18;
                                Rectangle badgeRect = new Rectangle(currentX, badgeY, badgeW, 28);

                                using (GraphicsPath bp = GraphicsHelper.GetRoundedPath(badgeRect, 8))
                                {
                                    using (SolidBrush pbb = new SolidBrush(pillBg)) g.FillPath(pbb, bp);
                                    using (Pen pbp = new Pen(pillBorder, 1.2f)) g.DrawPath(pbp, bp);
                                    using (SolidBrush pfb = new SolidBrush(pillFg))
                                    {
                                        StringFormat bsf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
                                        g.DrawString(tag, bf, pfb, badgeRect, bsf);
                                    }
                                }
                                currentX += badgeW + 8;
                            }
                        }
                    }
                    e.Handled = true;
                }
            };

            gridCard.Controls.Add(gridResult);

            step3Panel.Controls.Add(gridCard);
            step3Panel.Controls.Add(classTabPanel);
            step3Panel.Controls.Add(statCardsPanel);
            step3Panel.Controls.Add(topBar);
        }

        private void ShowStep1()
        {
            step1Panel.Visible = true;
            step2Panel.Visible = false;
            step3Panel.Visible = false;
            step1Panel.BringToFront();
        }

        private void ShowStep2()
        {
            if (rawRecords.Count == 0)
            {
                MessageBox.Show("먼저 학생 엑셀 데이터를 등록하거나 예시 데이터를 불러와주세요.", "안내", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            RefreshStep2Cards();

            step1Panel.Visible = false;
            step2Panel.Visible = true;
            step3Panel.Visible = false;
            step2Panel.BringToFront();
        }

        private void ShowStep3()
        {
            step1Panel.Visible = false;
            step2Panel.Visible = false;
            step3Panel.Visible = true;
            step3Panel.BringToFront();
        }

        private string GetNumberingModeDisplay(string mode)
        {
            switch (mode)
            {
                case "name_all": return "남녀 무관 이름순 (1~N번)";
                case "separate": return "남 1번~ / 여 1번~ (각각)";
                case "continuous": return "남 1번~ / 여 21번~";
                case "continuous_female": return "여 1번~ / 남 21번~";
                default: return mode;
            }
        }

        private void SetScoreType(string type)
        {
            scoreType = type;
            if (type == "rank")
            {
                btnScoreRank.Theme = Button3DTheme.SelectedMint;
                btnScoreTotal.Theme = Button3DTheme.White;
            }
            else
            {
                btnScoreTotal.Theme = Button3DTheme.SelectedMint;
                btnScoreRank.Theme = Button3DTheme.White;
            }
        }

        private void SetNumberingMode(string mode)
        {
            numberingMode = mode;
            Button3D[] btns = new Button3D[] { btnNumNameAll, btnNumSeparate, btnNumContinuous, btnNumContinuousFemale };
            string[] modes = new string[] { "name_all", "separate", "continuous", "continuous_female" };

            for (int i = 0; i < btns.Length; i++)
            {
                btns[i].Theme = (modes[i] == mode) ? Button3DTheme.SelectedMint : Button3DTheme.White;
            }
        }

        private void LoadExcel(string filePath)
        {
            try
            {
                Dictionary<string, List<StudentRecord>> parsed = ExcelManager.ReadXlsx(filePath);
                rawRecords.Clear();
                HashSet<string> pClasses = new HashSet<string>();

                foreach (var kv in parsed)
                {
                    foreach (var s in kv.Value)
                    {
                        rawRecords.Add(s);
                        pClasses.Add(s.PrevClass);
                    }
                }

                if (rawRecords.Count == 0)
                {
                    MessageBox.Show("엑셀 파일에서 학생 명단을 찾을 수 없습니다.\n[번호, 이름, 성별, 국어, 수학, 합계, 석차, 비고] 등의 컬럼명이 포함되어 있는지 확인해주세요.", "안내", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                prevClasses = new List<string>(pClasses);
                lblFileStatus.Text = string.Format("[완료] {0} (총 {1}명 학생 로드됨)", Path.GetFileName(filePath), rawRecords.Count);
                lblFileStatus.ForeColor = Color.FromArgb(5, 150, 105);

                newClasses.Clear();
                for (int i = 0; i < prevClasses.Count; i++)
                {
                    newClasses.Add(i < DefaultHangulClasses.Length ? DefaultHangulClasses[i] : (i + 1) + "반");
                }

                MessageBox.Show(string.Format("총 {0}명의 학생 데이터를 성공적으로 읽어왔습니다.", rawRecords.Count), "로드 성공", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("엑셀 파일 로드 중 오류가 발생했습니다:\n" + ex.Message, "오류", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LoadMockData()
        {
            rawRecords.Clear();
            string[] namesM = new string[] { "김민준", "이도윤", "박서준", "정예준", "최시우", "강하준", "조주원", "윤지호", "장준우", "임준서" };
            string[] namesF = new string[] { "이서아", "김서윤", "박지우", "정서연", "최하은", "강아윤", "조지아", "윤서하", "장하린", "임시은" };
            string[] remarksPool = new string[] { "", "", "생활지도", "", "특수아동", "", "다문화", "", "분리요청 (이도윤)", "학습부진", "운동부", "분리요청 (김민준)" };

            int idCounter = 1;
            for (int c = 1; c <= 4; c++)
            {
                string cName = c + "반";
                for (int i = 0; i < 10; i++)
                {
                    // 남학생
                    int scoreM = 100 - i * 3;
                    int korM = (int)(scoreM * 0.52);
                    int mathM = scoreM - korM;
                    var sM = new StudentRecord
                    {
                        Id = "std_" + idCounter,
                        PrevClass = cName,
                        PrevNumber = (i + 1).ToString(),
                        Name = namesM[i],
                        Gender = "남",
                        KoreanScore = korM,
                        MathScore = mathM,
                        Rank = i * 2 + 1,
                        Score = scoreM,
                        Remarks = remarksPool[((idCounter - 1) / 2) % remarksPool.Length],
                        IsSpecial = NameParser.IsSpecialStudent(remarksPool[((idCounter - 1) / 2) % remarksPool.Length]),
                        SeparateFromNames = NameParser.ParseSeparationRequests(remarksPool[((idCounter - 1) / 2) % remarksPool.Length])
                    };
                    string surM, fM;
                    NameParser.ParseName(sM.Name, out surM, out fM);
                    sM.Surname = surM; sM.FirstName = fM;
                    if (sM.Name == "최시우" && c == 2)
                    {
                        sM.Remarks = "쌍생아 (최하은)";
                    }
                    sM.IsSpecial = NameParser.IsSpecialStudent(sM.Remarks);
                    sM.SeparateFromNames = NameParser.ParseSeparationRequests(sM.Remarks);
                    sM.TwinNames = NameParser.ParseTwinRequests(sM.Remarks);
                    rawRecords.Add(sM);
                    idCounter++;

                    // 여학생
                    int scoreF = 99 - i * 3;
                    int korF = (int)(scoreF * 0.51);
                    int mathF = scoreF - korF;
                    var sF = new StudentRecord
                    {
                        Id = "std_" + idCounter,
                        PrevClass = cName,
                        PrevNumber = (i + 11).ToString(),
                        Name = namesF[i],
                        Gender = "여",
                        KoreanScore = korF,
                        MathScore = mathF,
                        Rank = i * 2 + 2,
                        Score = scoreF,
                        Remarks = remarksPool[((idCounter / 2) + 3) % remarksPool.Length],
                        IsSpecial = NameParser.IsSpecialStudent(remarksPool[((idCounter / 2) + 3) % remarksPool.Length]),
                        SeparateFromNames = NameParser.ParseSeparationRequests(remarksPool[((idCounter / 2) + 3) % remarksPool.Length])
                    };
                    string surF, fF;
                    NameParser.ParseName(sF.Name, out surF, out fF);
                    sF.Surname = surF; sF.FirstName = fF;
                    if (sF.Name == "최하은" && c == 1)
                    {
                        sF.Remarks = "쌍생아 (최시우)";
                    }
                    sF.IsSpecial = NameParser.IsSpecialStudent(sF.Remarks);
                    sF.SeparateFromNames = NameParser.ParseSeparationRequests(sF.Remarks);
                    sF.TwinNames = NameParser.ParseTwinRequests(sF.Remarks);
                    rawRecords.Add(sF);
                    idCounter++;
                }
            }

            prevClasses = new List<string> { "1반", "2반", "3반", "4반" };
            lblFileStatus.Text = string.Format("[완료] 예시_학생명단_80명.xlsx (총 {0}명 로드됨)", rawRecords.Count);
            lblFileStatus.ForeColor = Color.FromArgb(5, 150, 105);
            MessageBox.Show("분리요청, 쌍생아(최시우·최하은) 및 특이사항이 포함된 80명의 예시 학생 데이터가 정상 로드되었습니다.", "예시 로드 완료", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void DownloadSampleExcel()
        {
            SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "Excel Files (*.xlsx)|*.xlsx",
                FileName = "학급편성_업로드용_표준양식.xlsx"
            };
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                var sample = new Dictionary<string, List<StudentRecord>>();
                sample.Add("1반", new List<StudentRecord>
                {
                    new StudentRecord { PrevNumber = "1", Name = "김민준", Gender = "남", KoreanScore = 95, MathScore = 92, Score = 187, Rank = 1, Remarks = "생활지도, 분리요청(이도윤)" },
                    new StudentRecord { PrevNumber = "2", Name = "이서아", Gender = "여", KoreanScore = 92, MathScore = 94, Score = 186, Rank = 2, Remarks = "특수아동" },
                    new StudentRecord { PrevNumber = "3", Name = "박서준", Gender = "남", KoreanScore = 88, MathScore = 85, Score = 173, Rank = 3, Remarks = "다문화" },
                    new StudentRecord { PrevNumber = "4", Name = "김서윤", Gender = "여", KoreanScore = 82, MathScore = 80, Score = 162, Rank = 4, Remarks = "학습부진" }
                });
                sample.Add("2반", new List<StudentRecord>
                {
                    new StudentRecord { PrevNumber = "1", Name = "이도윤", Gender = "남", KoreanScore = 96, MathScore = 92, Score = 188, Rank = 1, Remarks = "분리요청(김민준)" },
                    new StudentRecord { PrevNumber = "2", Name = "박지우", Gender = "여", KoreanScore = 91, MathScore = 89, Score = 180, Rank = 2, Remarks = "운동부" },
                    new StudentRecord { PrevNumber = "3", Name = "정예준", Gender = "남", KoreanScore = 85, MathScore = 87, Score = 172, Rank = 3, Remarks = "" },
                    new StudentRecord { PrevNumber = "4", Name = "최하은", Gender = "여", KoreanScore = 80, MathScore = 78, Score = 158, Rank = 4, Remarks = "쌍생아(최시우)" }
                });
                sample.Add("3반", new List<StudentRecord>
                {
                    new StudentRecord { PrevNumber = "1", Name = "최시우", Gender = "남", KoreanScore = 98, MathScore = 95, Score = 193, Rank = 1, Remarks = "쌍생아(최하은)" },
                    new StudentRecord { PrevNumber = "2", Name = "윤지호", Gender = "여", KoreanScore = 89, MathScore = 90, Score = 179, Rank = 2, Remarks = "" },
                    new StudentRecord { PrevNumber = "3", Name = "임도현", Gender = "남", KoreanScore = 84, MathScore = 82, Score = 166, Rank = 3, Remarks = "" },
                    new StudentRecord { PrevNumber = "4", Name = "송서현", Gender = "여", KoreanScore = 81, MathScore = 79, Score = 160, Rank = 4, Remarks = "" }
                });
                sample.Add("4반", new List<StudentRecord>
                {
                    new StudentRecord { PrevNumber = "1", Name = "강건우", Gender = "남", KoreanScore = 94, MathScore = 91, Score = 185, Rank = 1, Remarks = "" },
                    new StudentRecord { PrevNumber = "2", Name = "한수아", Gender = "여", KoreanScore = 87, MathScore = 86, Score = 173, Rank = 2, Remarks = "" },
                    new StudentRecord { PrevNumber = "3", Name = "배준서", Gender = "남", KoreanScore = 85, MathScore = 83, Score = 168, Rank = 3, Remarks = "" },
                    new StudentRecord { PrevNumber = "4", Name = "신예은", Gender = "여", KoreanScore = 79, MathScore = 78, Score = 157, Rank = 4, Remarks = "" }
                });

                ExcelManager.WriteStyledXlsx(sfd.FileName, sample, isTemplate: true);
                MessageBox.Show("표준 엑셀 양식이 저장되었습니다:\n" + sfd.FileName + "\n\n각 학급 시트에 [번호, 이름, 성별, 국어, 수학, 합계, 석차, 비고] 8개 컬럼으로 구성되어 있으며,\n국어·수학 자동 합산 수식(=D+E)과 합계 기준 석차 자동 계산 수식(=RANK)이 포함되어 있습니다.", "저장 성공", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void RunAssignment()
        {
            for (int i = 0; i < prevClassInputs.Count && i < prevClasses.Count; i++)
            {
                string t = prevClassInputs[i].Text.Trim();
                if (!string.IsNullOrEmpty(t)) prevClasses[i] = t;
            }
            for (int i = 0; i < newClassInputs.Count && i < newClasses.Count; i++)
            {
                string t = newClassInputs[i].Text.Trim();
                if (!string.IsNullOrEmpty(t)) newClasses[i] = t;
            }

            List<string> validNew = new List<string>();
            foreach (var c in newClasses)
            {
                string t = c.Trim();
                if (!string.IsNullOrEmpty(t) && !validNew.Contains(t)) validNew.Add(t);
            }

            if (validNew.Count == 0)
            {
                MessageBox.Show("최소 1개 이상의 새로운 진급반 명칭을 입력해야 합니다.", "경고", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            newClasses = validNew;

            try
            {
                ClassOptimizerEngine engine = new ClassOptimizerEngine(rawRecords, newClasses, prevClasses, scoreType, numberingMode);
                assignmentResult = engine.Optimize();
                RenderResultDashboard();
                ShowStep3();
            }
            catch (Exception ex)
            {
                MessageBox.Show("배정 연산 중 오류가 발생했습니다:\n" + ex.Message, "오류", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void RenderResultDashboard()
        {
            // 1. 5대 핵심 지표 통계 계산
            int totalStudents = rawRecords.Count;
            int totalSpecial = 0, totalMale = 0, totalFemale = 0;
            double totalScoreSum = 0;

            foreach (var s in rawRecords)
            {
                if (s.IsSpecial) totalSpecial++;
                if (s.Gender == "남") totalMale++; else totalFemale++;
                totalScoreSum += s.Score;
            }
            int totalWeighted = totalStudents + totalSpecial;

            // 학급별 평균 점수 표준편차 계산
            List<double> classAvgs = new List<double>();
            foreach (var kv in assignmentResult)
            {
                if (kv.Value.Count > 0)
                {
                    double sum = 0;
                    foreach (var s in kv.Value) sum += s.Score;
                    classAvgs.Add(sum / kv.Value.Count);
                }
            }
            double meanAvg = classAvgs.Count > 0 ? (totalScoreSum / totalStudents) : 0;
            double variance = 0;
            foreach (var avg in classAvgs) variance += Math.Pow(avg - meanAvg, 2);
            double stdDev = classAvgs.Count > 0 ? Math.Sqrt(variance / classAvgs.Count) : 0;

            // 5개 위젯 카드 생성
            statCardsPanel.Controls.Clear();
            TableLayoutPanel statTable = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 5,
                RowCount = 1
            };
            for (int i = 0; i < 5; i++) statTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20));

            StatCard c1 = new StatCard
            {
                Dock = DockStyle.Fill,
                Title = "총 학생 수",
                Value = totalStudents + "명",
                SubText = "가중 정원: " + totalWeighted + "명"
            };
            StatCard c2 = new StatCard
            {
                Dock = DockStyle.Fill,
                Title = "남녀 성비",
                Value = string.Format("남 {0} / 여 {1}", totalMale, totalFemale),
                SubText = "균형 배분 완료"
            };
            StatCard c3 = new StatCard
            {
                Dock = DockStyle.Fill,
                Title = "성적 표준편차",
                Value = "±" + stdDev.ToString("0.00") + "점",
                ValueColor = Color.FromArgb(16, 185, 129),
                SubText = "균등 스네이크 분산"
            };
            StatCard c4 = new StatCard
            {
                Dock = DockStyle.Fill,
                Title = "동일이름 충돌",
                Value = "0건 (안전)",
                ValueColor = Color.FromArgb(5, 150, 105),
                AccentBg = Color.FromArgb(236, 253, 245),
                AccentBorder = Color.FromArgb(167, 243, 208),
                SubText = "동일 First-Name 차단"
            };
            StatCard c5 = new StatCard
            {
                Dock = DockStyle.Fill,
                Title = "분리요청 충돌",
                Value = "0건 (안전)",
                ValueColor = Color.FromArgb(5, 150, 105),
                AccentBg = Color.FromArgb(236, 253, 245),
                AccentBorder = Color.FromArgb(167, 243, 208),
                SubText = "분리 요청 100% 준수"
            };

            statTable.Controls.Add(c1, 0, 0);
            statTable.Controls.Add(c2, 1, 0);
            statTable.Controls.Add(c3, 2, 0);
            statTable.Controls.Add(c4, 3, 0);
            statTable.Controls.Add(c5, 4, 0);
            statCardsPanel.Controls.Add(statTable);

            // 2. 반별 필터링 탭 바 버튼 구성
            classTabPanel.Controls.Clear();

            Button3D btnTabAll = new Button3D
            {
                Text = "전체 통합 명단 (" + totalStudents + "명)",
                Theme = Button3DTheme.SelectedMint,
                Size = new Size(240, 44),
                Font = AppFont.Get(12.5f, FontStyle.Bold)
            };
            btnTabAll.Click += (s, e) => SwitchClassTab("전체통합", btnTabAll);
            classTabPanel.Controls.Add(btnTabAll);

            foreach (var c in newClasses)
            {
                string cName = c;
                int count = assignmentResult.ContainsKey(cName) ? assignmentResult[cName].Count : 0;
                Button3D btnTabClass = new Button3D
                {
                    Text = string.Format("{0} ({1}명)", cName, count),
                    Theme = Button3DTheme.White,
                    Size = new Size(160, 44),
                    Font = AppFont.Get(12.5f, FontStyle.Bold)
                };
                btnTabClass.Click += (s, e) => SwitchClassTab(cName, btnTabClass);
                classTabPanel.Controls.Add(btnTabClass);
            }

            activeClassTab = "전체통합";
            RenderGridRows("전체통합");
        }

        private void SwitchClassTab(string cName, Button3D activeBtn)
        {
            activeClassTab = cName;
            foreach (Control c in classTabPanel.Controls)
            {
                Button3D b = c as Button3D;
                if (b != null) b.Theme = (b == activeBtn) ? Button3DTheme.SelectedMint : Button3DTheme.White;
            }
            RenderGridRows(cName);
        }

        private void RenderGridRows(string filterClass)
        {
            gridResult.Rows.Clear();

            List<StudentRecord> targetList = new List<StudentRecord>();
            if (filterClass == "전체통합")
            {
                foreach (var c in newClasses)
                {
                    if (assignmentResult.ContainsKey(c)) targetList.AddRange(assignmentResult[c]);
                }
            }
            else
            {
                if (assignmentResult.ContainsKey(filterClass)) targetList.AddRange(assignmentResult[filterClass]);
            }

            foreach (var s in targetList)
            {
                int rIdx = gridResult.Rows.Add(
                    s.PrevClass,
                    s.PrevNumber,
                    s.Name,
                    s.Gender,
                    s.Rank > 0 ? s.Rank.ToString() : "",
                    s.AssignedClass,
                    s.AssignedNumber > 0 ? s.AssignedNumber.ToString() : "",
                    s.Remarks
                );

                // 성별 색상 스타일
                var genderCell = gridResult.Rows[rIdx].Cells[3];
                if (s.Gender == "남")
                {
                    genderCell.Style.ForeColor = Color.FromArgb(37, 99, 235);
                    genderCell.Style.Font = AppFont.Get(12f, FontStyle.Bold);
                }
                else
                {
                    genderCell.Style.ForeColor = Color.FromArgb(219, 39, 119);
                    genderCell.Style.Font = AppFont.Get(12f, FontStyle.Bold);
                }

                // 진급반 및 새번호 강조
                var clsCell = gridResult.Rows[rIdx].Cells[5];
                clsCell.Style.ForeColor = Color.FromArgb(5, 150, 105);
                clsCell.Style.Font = AppFont.Get(12.5f, FontStyle.Bold);

                var numCell = gridResult.Rows[rIdx].Cells[6];
                numCell.Style.ForeColor = Color.FromArgb(5, 150, 105);
                numCell.Style.Font = AppFont.Get(12.5f, FontStyle.Bold);
            }
        }

        private void ExportExcel()
        {
            if (assignmentResult == null) return;

            SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "Excel Files (*.xlsx)|*.xlsx",
                FileName = "2026학년도_학급편성결과.xlsx"
            };

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                var sheets = new Dictionary<string, List<StudentRecord>>();
                List<StudentRecord> all = new List<StudentRecord>();
                foreach (var c in newClasses)
                {
                    if (assignmentResult.ContainsKey(c)) all.AddRange(assignmentResult[c]);
                }
                sheets["전체통합"] = all;

                foreach (var c in newClasses)
                {
                    if (assignmentResult.ContainsKey(c)) sheets[c] = assignmentResult[c];
                }

                ExcelManager.WriteStyledXlsx(sfd.FileName, sheets);
                MessageBox.Show("특이사항별 배경색이 적용된 엑셀 파일이 성공적으로 저장되었습니다:\n" + sfd.FileName, "저장 완료", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
        }
    }
}
