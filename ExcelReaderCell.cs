namespace ExcelReader
{
    public class ExcelReaderCell
    {
        private string text;
        private string formula;
        private string comment;

        public ExcelReaderCell()
        {
        }

        public void SetText(
            string text)
        {
            this.text = text;
        }

        public string GetText()
        {
            return text;
        }

        public void SetFormula(
            string formula)
        {
            this.formula = formula;
        }

        public string GetFormula()
        {
            return formula;
        }

        public void SetComment(
            string comment)
        {
            this.comment = comment;
        }

        public string GetComment()
        {
            return comment;
        }
    }
}
