
namespace ExcelExporterImporter.Common
{
    public static class MyExtensions
    {
        /// <summary>
        ///     Add a slash before the character "
        /// </summary>
        /// <param name="sText">Text to format</param>
        /// <returns>The result of the text</returns>
        public static string AddSlashes(this string sText)
        {
            if (sText != "" && sText != null)
            {
                sText = sText.Trim().Replace("\"", "\\\"");
                sText = sText.Trim().Replace("'", "\'");
            }

            return sText;
        }
    }
}