using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Xml;

namespace ExcelDiffAggregator.Tests
{
    // Minimal .xlsx reader for tests on machines without Excel: first worksheet only,
    // values like Excel's Value2 (numbers as double, text as string), 1-based array, plus a formula mask.
    static class XlsxReader
    {
        private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

        public static object[,] ReadFirstSheet(string path, out bool[,] formulas, out string sheetName)
        {
            using (ZipArchive zip = ZipFile.OpenRead(path))
            {
                List<string> shared = new List<string>();
                ZipArchiveEntry ss = zip.GetEntry("xl/sharedStrings.xml");
                if (ss != null)
                {
                    XmlDocument d = Load(ss);
                    foreach (XmlNode si in d.GetElementsByTagName("si", Ns))
                    {
                        string text = "";
                        foreach (XmlNode t in ((XmlElement)si).GetElementsByTagName("t", Ns)) text += t.InnerText;
                        shared.Add(text);
                    }
                }

                XmlDocument wb = Load(zip.GetEntry("xl/workbook.xml"));
                XmlElement sheet = (XmlElement)wb.GetElementsByTagName("sheet", Ns)[0];
                sheetName = sheet.GetAttribute("name");
                string rid = sheet.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                XmlDocument rels = Load(zip.GetEntry("xl/_rels/workbook.xml.rels"));
                string target = null;
                foreach (XmlElement rel in rels.GetElementsByTagName("Relationship", "http://schemas.openxmlformats.org/package/2006/relationships"))
                {
                    if (rel.GetAttribute("Id") == rid) target = rel.GetAttribute("Target");
                }
                target = target.TrimStart('/');
                if (!target.StartsWith("xl/")) target = "xl/" + target;

                XmlDocument ws = Load(zip.GetEntry(target));
                Dictionary<long, object> values = new Dictionary<long, object>();
                HashSet<long> formulaCells = new HashSet<long>();
                int maxR = 1, maxC = 1;
                foreach (XmlElement c in ws.GetElementsByTagName("c", Ns))
                {
                    int r, col;
                    ParseRef(c.GetAttribute("r"), out r, out col);
                    string type = c.GetAttribute("t");
                    XmlNode v = c.GetElementsByTagName("v", Ns).Count > 0 ? c.GetElementsByTagName("v", Ns)[0] : null;
                    object val = null;
                    if (type == "s" && v != null) val = shared[int.Parse(v.InnerText, CultureInfo.InvariantCulture)];
                    else if (type == "inlineStr") val = c.InnerText;
                    else if (type == "str" && v != null) val = v.InnerText;
                    else if (v != null)
                    {
                        double d;
                        val = double.TryParse(v.InnerText, NumberStyles.Float, CultureInfo.InvariantCulture, out d) ? (object)d : v.InnerText;
                    }
                    long id = (long)r * 20000 + col;
                    if (c.GetElementsByTagName("f", Ns).Count > 0) formulaCells.Add(id);
                    if (val == null && !formulaCells.Contains(id)) continue;
                    values[id] = val;
                    maxR = Math.Max(maxR, r);
                    maxC = Math.Max(maxC, col);
                }

                object[,] arr = new object[maxR + 1, maxC + 1];
                formulas = new bool[maxR + 1, maxC + 1];
                foreach (KeyValuePair<long, object> kv in values)
                {
                    int r = (int)(kv.Key / 20000), col = (int)(kv.Key % 20000);
                    arr[r, col] = kv.Value;
                    if (formulaCells.Contains(kv.Key)) formulas[r, col] = true;
                }
                return arr;
            }
        }

        private static XmlDocument Load(ZipArchiveEntry e)
        {
            XmlDocument d = new XmlDocument();
            using (Stream s = e.Open()) d.Load(s);
            return d;
        }

        private static void ParseRef(string a1, out int row, out int col)
        {
            col = 0;
            int i = 0;
            while (i < a1.Length && char.IsLetter(a1[i])) { col = col * 26 + (char.ToUpperInvariant(a1[i]) - 'A' + 1); i++; }
            row = int.Parse(a1.Substring(i), CultureInfo.InvariantCulture);
        }
    }
}
