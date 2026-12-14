dotnet
{
    assembly("Microsoft.Dynamics.Nav.OpenXml")
    {
        type("Microsoft.Dynamics.Nav.OpenXml.Spreadsheet.WorkbookWriter"; "Microsoft.Dynamics.Nav.OpenXml.Spreadsheet.WorkbookWriter")
        {
            //IsControlAddIn = true;
        }
        //type(IEnumerator;IEnumerator){}

    }

    //IsControlAddIn =
    assembly("DocumentFormat.OpenXml")
    {
        type("DocumentFormat.OpenXml.Spreadsheet.OrientationValues"; OrientationValues)
        {

        }
        type(DocumentFormat.OpenXml.Spreadsheet.Fill; Fill)
        {
            //IsControlAddIn = true;
        }

        type(DocumentFormat.OpenXml.Spreadsheet.PatternFill; PatternFill)
        {
            //IsControlAddIn = true;
        }
        type(DocumentFormat.OpenXml.Spreadsheet.BackgroundColor; BackgroundColor)
        {
            //IsControlAddIn = true;
        }
        type(DocumentFormat.OpenXml.Spreadsheet.ForegroundColor; ForegroundColor)
        {
            //IsControlAddIn = true;
        }
        type(DocumentFormat.OpenXml.Spreadsheet.Font; Font)
        {
            //IsControlAddIn = true;
        }
        type(DocumentFormat.OpenXml.Spreadsheet.PatternValues; PatternValues)
        {


            //IsControlAddIn = true;
        }
        type("DocumentFormat.OpenXml.Spreadsheet.Color"; FontColor)
        { }





    }
    assembly("DocumentFormat.OpenXml.Framework")
    {
        type(DocumentFormat.OpenXml.HexBinaryValue; HexBinaryValue) { }
        type(DocumentFormat.OpenXml.UInt32Value; UInt32Value) { }
        type(DocumentFormat.OpenXml.DoubleValue; DoubleValue) { }
        type(DocumentFormat.OpenXml.StringValue; StringValue) { }
    }
    assembly(mscorlib)
    {
        type("System.Text.StringBuilder"; TextStringBuilder)
        { }

        type("System.String"; String)
        { }



    }

    assembly("System.IO")
    {

        type("System.IO.StreamWriter"; StreamWriter)
        { }
        type("System.IO.Stream"; Stream)
        { }

    }
    assembly("System.Xml")
    {
        type("System.Xml.XmlDocument"; XmlDocument)
        {
            //IsControlAddIn = true;
        }
        type("System.Xml.XmlTextWriter"; XmlTextWriter)
        { }


    }
    assembly("System.Drawing.Common")
    {
        type("System.Drawing.Bitmap"; "Drawing.Bitmap") { }
        type("System.Drawing.Graphics"; "Drawing.Graphics") { }
        type("System.Drawing.SolidBrush"; "Drawing.SolidBrush") { }
        type("System.Drawing.Imaging.ImageFormat"; "Drawing.ImageFormat") { }
    }
    assembly("System.Drawing.Primitives")
    {
        type("System.Drawing.Color"; "Drawing.Color") { }
        type("System.Drawing.ColorTranslator"; "Drawing.ColorTranslator") { }
    }






}
