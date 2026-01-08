
using Azure.Identity;
using Microsoft.Graph;
using System;
using System.Threading.Tasks;

namespace SharePointReadList
{
    class Program
    {
        static async Task Main(string[] args)
        {
            // ===============================
            // 🔐 Azure App Registration details
            // ===============================
            string tenantId = "b7486113-cd11-4f71-bdb5-cbeb46cf13e0";
            string clientId = "7112b0a6-470b-46ff-aff6-d82176e16889";
            string clientSecret = "";

            // ===============================
            // 🌐 SharePoint details
            // ===============================
            string tenantName = "cams659";
            string sitePath = "/sites/Intakes";
            string listName = "PrepayPost";

            // ===============================
            // 🔑 Authenticate (App-only)
            // ===============================
            var credential = new ClientSecretCredential(
                tenantId,
                clientId,
                clientSecret
            );

            var graphClient = new GraphServiceClient(credential);

            // ===============================
            // 🆔 STEP 1: Get SITE ID
            // ===============================
            var site = await graphClient
                .Sites[$"{tenantName}.sharepoint.com:{sitePath}"]
                .GetAsync();

            string siteId = site.Id;

            Console.WriteLine($"Site ID: {siteId}");

            // ===============================
            // 🆔 STEP 2: Get LIST ID
            // ===============================
            var lists = await graphClient
                .Sites[siteId]
                .Lists
                .GetAsync();

            var list = lists.Value.Find(l =>
                l.DisplayName.Equals(listName, StringComparison.OrdinalIgnoreCase));

            if (list == null)
            {
                Console.WriteLine("List not found.");
                return;
            }

            Console.WriteLine($"List ID: {list.Id}");
            Console.WriteLine("--------------------------------");

            // ===============================
            // 📄 STEP 3: Read LIST ITEMS
            // ===============================
            var items = await graphClient
                .Sites[siteId]
                .Lists[list.Id]
                .Items
                .GetAsync(request =>
                {
                    request.QueryParameters.Expand = new[] { "fields" };
                });

            foreach (var item in items.Value)
            {
                var fields = item.Fields.AdditionalData; 
                string title = fields.ContainsKey("Title") ? fields["Title"]?.ToString() : "";
                string name = fields.ContainsKey("Name") ? fields["Name"]?.ToString() : "";
                string mailId = fields.ContainsKey("MailId") ? fields["MailId"]?.ToString() : "";
                string phone = fields.ContainsKey("Phone") ? fields["Phone"]?.ToString() : "";
                Console.WriteLine($"Title: {title}, Name: {name}, MailId: {mailId}, Phone: {phone}");
                
            }

            Console.WriteLine("--------------------------------");
            Console.WriteLine("Done.");
        }
    }
}
