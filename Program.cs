using Microsoft.SharePoint;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Text_Replace_Console_Application
{
    class Program
    {
        private static string SITE_URL => Cfg("SiteUrl");
        private static string LIST_NAME => Cfg("ListName");
        private static string OLD_SEGMENT => Cfg("OldSegment");
        private static string NEW_SEGMENT => Cfg("NewSegment");

        private static List<string> HYPERLINK_COLUMNS => CfgList("HyperlinkColumns");

        // Helpers

        private static string Cfg(string key)
        {
            string value = ConfigurationManager.AppSettings[key];
            if (string.IsNullOrEmpty(value))
                throw new Exception("Missing App.config key: " + key);
            return value;
        }

        private static List<string> CfgList(string key)
        {
            string raw = ConfigurationManager.AppSettings[key] ?? "";
            var list = new List<string>();
            foreach (string part in raw.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string col = part.Trim();
                if (!string.IsNullOrEmpty(col))
                    list.Add(col);
            }
            return list;
        }

        // Replace PWS with PCW regradless of case sentivity
        static string ReplaceAllOccurrences(string source, string oldValue, string newValue)
        {
            if (string.IsNullOrEmpty(source) || string.IsNullOrEmpty(oldValue))
                return source;

            var result = new StringBuilder();
            int currentPos = 0;

            while (currentPos < source.Length)
            {
                int matchIndex = source.IndexOf(oldValue, currentPos, StringComparison.OrdinalIgnoreCase);

                if (matchIndex < 0)
                {
                    // No more matches — append the rest and stop
                    result.Append(source.Substring(currentPos));
                    break;
                }

                // Append everything before the match, then the replacement
                result.Append(source.Substring(currentPos, matchIndex - currentPos));
                result.Append(newValue);

                // Move past the matched segment
                currentPos = matchIndex + oldValue.Length;
            }

            return result.ToString();
        }

        // Display Configuration
        static void Main(string[] args)
        {
            Console.WriteLine("[{0}] HyperlinkFixer started.", DateTime.Now);
            Console.WriteLine("[{0}] Site    : {1}", DateTime.Now, SITE_URL);
            Console.WriteLine("[{0}] List    : {1}", DateTime.Now, LIST_NAME);
            Console.WriteLine("[{0}] Replace : '{1}'  ->  '{2}'", DateTime.Now, OLD_SEGMENT, NEW_SEGMENT);
            Console.WriteLine("[{0}] Columns : {1}", DateTime.Now, string.Join(", ", HYPERLINK_COLUMNS));
            Console.WriteLine();

            if (HYPERLINK_COLUMNS.Count == 0)
            {
                Console.WriteLine("[{0}] ERROR: No columns specified in App.config key 'HyperlinkColumns'. Exiting.", DateTime.Now);
                Console.WriteLine("\nPress any key to exit...");
                Console.ReadKey();
                return;
            }

            SPSite site = null;
            SPWeb web = null;

            try
            {
                SPSecurity.RunWithElevatedPrivileges(delegate ()
                {
                    site = new SPSite(SITE_URL);
                    web = site.OpenWeb();
                });

                SPList list = web.Lists[LIST_NAME];

                SPQuery query = new SPQuery();
                query.Query = "<OrderBy><FieldRef Name='ID' Ascending='TRUE' /></OrderBy>";
                query.RowLimit = 0; // 0 = no limit, return everything

                SPListItemCollection items = list.GetItems(query);

                Console.WriteLine("[{0}] Total items found: {1}", DateTime.Now, items.Count);
                Console.WriteLine();

                int totalUpdated = 0;
                int totalSkipped = 0;
                int totalErrors = 0;

                foreach (SPListItem item in items)
                {
                    try
                    {
                        bool itemModified = FixHyperlinkColumns(item, web);

                        if (itemModified) totalUpdated++;
                        else totalSkipped++;
                    }
                    catch (Exception ex)
                    {
                        totalErrors++;
                        Console.WriteLine("[{0}] ERROR on item ID {1}: {2}", DateTime.Now, item.ID, ex.Message);
                    }
                }

                Console.WriteLine();
                Console.WriteLine("[{0}] ---- Run complete ----", DateTime.Now);
                Console.WriteLine("[{0}] Items updated : {1}", DateTime.Now, totalUpdated);
                Console.WriteLine("[{0}] Items skipped : {1} (no change needed)", DateTime.Now, totalSkipped);
                Console.WriteLine("[{0}] Items errored : {1}", DateTime.Now, totalErrors);
            }
            catch (Exception ex)
            {
                Console.WriteLine("[{0}] FATAL ERROR: {1}", DateTime.Now, ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                if (web != null) web.Dispose();
                if (site != null) site.Dispose();
            }

            Console.WriteLine();
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }

        // -------------------------------------------------------------------------
        // Core fix logic — processes one list item across all configured columns.
        // Returns true if at least one column was updated and saved.
        // -------------------------------------------------------------------------

        static bool FixHyperlinkColumns(SPListItem item, SPWeb web)
        {
            bool anyColumnChanged = false;

            foreach (string colName in HYPERLINK_COLUMNS)
            {
                // Skip if column doesn't exist on the list
                if (!FieldExists(item, colName))
                {
                    Console.WriteLine("  Item {0}: Column '{1}' not found on list — skipping.", item.ID, colName);
                    continue;
                }

                object rawValue = item[colName];

                // Skip if column is empty
                if (rawValue == null || string.IsNullOrEmpty(rawValue.ToString()))
                    continue;

                // Log the raw stored value so we can see exactly what SharePoint holds
                Console.WriteLine("  Item {0}: Column '{1}' raw value: [{2}]", item.ID, colName, rawValue.ToString());

                // Parse as SPFieldUrlValue — gives us .Url and .Description separately
                SPFieldUrlValue urlValue = new SPFieldUrlValue(rawValue.ToString());
                string originalUrl = urlValue.Url ?? string.Empty;

                // Run case-insensitive replace on the full URL string
                string fixedUrl = ReplaceAllOccurrences(originalUrl, OLD_SEGMENT, NEW_SEGMENT);

                // If nothing changed, move on
                if (string.Equals(originalUrl, fixedUrl, StringComparison.Ordinal))
                    continue;

                Console.WriteLine("    Before : {0}", originalUrl);
                Console.WriteLine("    After  : {0}", fixedUrl);

                // Write back — description is preserved untouched
                urlValue.Url = fixedUrl;
                item[colName] = urlValue;
                anyColumnChanged = true;
            }

            if (anyColumnChanged)
            {
                web.AllowUnsafeUpdates = true;
                // SystemUpdate(false) — preserves Modified/ModifiedBy, doesn't bump version
                item.SystemUpdate(false);
                Console.WriteLine("  Item {0}: Saved.", item.ID);
            }

            return anyColumnChanged;
        }

        // -------------------------------------------------------------------------
        // Helper — checks whether a field internal name exists on the list
        // -------------------------------------------------------------------------

        static bool FieldExists(SPListItem item, string fieldInternalName)
        {
            try
            {
                SPField f = item.Fields.GetFieldByInternalName(fieldInternalName);
                return f != null;
            }
            catch
            {
                return false;
            }
        }
    }
}