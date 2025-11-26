using System;
using System.IO;
using System.Net;
using System.Text.Json;
using System.Threading.Tasks;
using Outlook = Microsoft.Office.Interop.Outlook; // קיצור שם ל-Outlook

namespace OutlookHelper
{
    class Program
    {
        static void Main(string[] args)
        {
            Console.WriteLine("Helper ל-Outlook פועל...");
            StartServer();
            Console.WriteLine("לחצי Enter לסגירת התוכנה.");
            Console.ReadLine(); // מחכה לסגירת המשתמש
        }

        static void StartServer()
        {
            HttpListener listener = new HttpListener();
            listener.Prefixes.Add("http://localhost:3001/createDraft/"); // פורט פנוי
            listener.Start();
            Console.WriteLine("ממתין לנתונים מה-Web app...");

            Task.Run(async () =>
            {
                while (true)
                {
                    var context = await listener.GetContextAsync();
                    await HandleRequest(context);
                }
            });
        }

        static async Task HandleRequest(HttpListenerContext context)
        {
            // מאפשר CORS תמיד
            context.Response.AddHeader("Access-Control-Allow-Origin", "*");
            context.Response.AddHeader("Access-Control-Allow-Methods", "POST, OPTIONS");
            context.Response.AddHeader("Access-Control-Allow-Headers", "*");

            // טיפול בבקשות OPTIONS (preflight)
            if (context.Request.HttpMethod == "OPTIONS")
            {
                context.Response.StatusCode = 200;
                context.Response.Close();
                return;
            }

            try
            {
                var request = context.Request;
                if (!request.HasEntityBody)
                {
                    context.Response.StatusCode = 400;
                    context.Response.Close();
                    return;
                }

                // קריאת ה-body של הבקשה
                string body;
                using (var reader = new StreamReader(request.InputStream))
                {
                    body = await reader.ReadToEndAsync();
                }

                // דה-סיריאליזציה ל-MailData
                var data = JsonSerializer.Deserialize<MailData>(body);

                if (data == null || data.Recipients == null || data.Subject == null || data.Body == null)
                {
                    Console.WriteLine("נתונים חסרים, לא ניתן ליצור טיוטות");
                    context.Response.StatusCode = 400;
                    context.Response.Close();
                    return;
                }

                string tempAttachmentPath = ""; // כרגע ריק

                CreateOutlookDrafts(data, tempAttachmentPath);

                // מחזירים OK לאחר טיפול מוצלח
                context.Response.StatusCode = 200;
                context.Response.Close();
            }
            catch (System.Exception ex)
            {
                Console.WriteLine("שגיאה: " + ex.Message);
                context.Response.StatusCode = 500;
                context.Response.Close();
            }
        }

        static void CreateOutlookDrafts(MailData data, string attachmentPath)
        {
            try
            {
                var outlookApp = new Outlook.Application();
                var ns = outlookApp.GetNamespace("MAPI");
                ns.Logon("", "", false, false);

                foreach (var recipient in data.Recipients)
                {
                    Outlook.MailItem mail = (Outlook.MailItem)outlookApp.CreateItem(Outlook.OlItemType.olMailItem);
                    mail.To = recipient;
                    mail.Subject = data.Subject;
                    mail.Body = data.Body;

                    if (!string.IsNullOrEmpty(attachmentPath) && File.Exists(attachmentPath))
                    {
                        mail.Attachments.Add(attachmentPath);
                    }

                    mail.Save(); // שומר כטיוטה
                    Console.WriteLine($"טיוטה נוצרה עבור {recipient}");
                }

                Console.WriteLine("כל הטיוטות נוצרו בהצלחה!");
            }
            catch (System.Exception ex)
            {
                Console.WriteLine("שגיאה ביצירת טיוטות Outlook: " + ex.Message);
            }
        }
    }

    class MailData
    {
        public string? Subject { get; set; }
        public string[]? Recipients { get; set; }
        public string? Body { get; set; }
    }
}
