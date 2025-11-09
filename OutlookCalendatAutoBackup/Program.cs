using System;
using System.IO;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookCalendatAutoBackup
{

    class Program
    {
        static void Main()
        {
            string exportPath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                "OutlookCalendarBackup.ics");

            var outlookApp = new Outlook.Application();
            var ns = outlookApp.GetNamespace("MAPI");
            Outlook.MAPIFolder calendar = ns.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderCalendar);

            Outlook.Items items = calendar.Items;
            items.IncludeRecurrences = true;
            items.Sort("[Start]");

            using (StreamWriter writer = new StreamWriter(exportPath, false))
            {
                writer.WriteLine("BEGIN:VCALENDAR");
                writer.WriteLine("VERSION:2.0");
                writer.WriteLine("PRODID:-//Outlook Export//EN");

                foreach (Outlook.AppointmentItem item in items)
                {
                    writer.WriteLine("BEGIN:VEVENT");
                    writer.WriteLine("SUMMARY:" + item.Subject);
                    writer.WriteLine("DTSTART:" + item.Start.ToUniversalTime().ToString("yyyyMMddTHHmmssZ"));
                    writer.WriteLine("DTEND:" + item.End.ToUniversalTime().ToString("yyyyMMddTHHmmssZ"));
                    if (!string.IsNullOrEmpty(item.Location))
                        writer.WriteLine("LOCATION:" + item.Location);
                    string description = "";
                    try
                    {
                        if (!string.IsNullOrEmpty(item.Body))
                            description = item.Body.Replace("\r\n", " ");
                    }
                    catch (System.Runtime.InteropServices.COMException)
                    {
                        description = ""; // pomiń, jeśli nie można pobrać
                    }
                    writer.WriteLine("DESCRIPTION:" + description);
                    writer.WriteLine("END:VEVENT");
                }

                writer.WriteLine("END:VCALENDAR");
            }

            Console.WriteLine($"Kalendarz wyeksportowany do: {exportPath}");
            Console.WriteLine("Naciśnij dowolny klawisz, aby zakończyć...");
            Console.ReadKey();
        }
    }

}