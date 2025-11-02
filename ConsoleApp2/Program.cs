using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using ClosedXML.Excel;

class Program {
    private static readonly string excelPath = @"C:\Users\philip.castillo\Desktop\FORECHECKING_20251015.xlsx";
    private static readonly string outputPath = @"C:\Users\philip.castillo\Desktop\FORECHECKING_20251015_checked.xlsx";

    private static readonly string authUrl = "https://internal-api.myoona.ph/issuance-ms/authenticate";
    private static readonly string policyUrl = "https://internal-api.myoona.ph/issuance-ms/policy/details?policyNumber={0}&type=C";

    private static readonly string clientId = "digital_kh_prd";
    private static readonly string secretKey = "kahoonaXPrduCss6bLED87URco2";

    static async Task Main(string[] args) {
        try {
            Console.WriteLine("Authenticating...");
            string token = await GetToken();

            if (string.IsNullOrEmpty(token)) {
                Console.WriteLine("Failed to authenticate. Exiting...");
                return;
            }

            Console.WriteLine("Opening Excel...");
            using (var workbook = new XLWorkbook(excelPath)) {
                var ws = workbook.Worksheet(1); // First sheet
                int lastRow = ws.LastRowUsed().RowNumber();

                // Optional: Add headers if missing
                ws.Cell(1, 3).Value = "Status";
                ws.Cell(1, 4).Value = "User ID";
                ws.Cell(1, 5).Value = "JSON Message";
                ws.Cell(1, 6).Value = "Raw Response";

                for (int row = 2; row <= lastRow; row++) // Skip header row
                {
                    string policyNumber = ws.Cell(row, 2).GetString(); // Column B

                    if (!string.IsNullOrEmpty(policyNumber)) {
                        Console.WriteLine($"Processing PolicyNumber: {policyNumber} ...");

                        var (status, rawResponse) = await GetPolicyStatus(token, policyNumber);

                        Console.WriteLine($" → Result: {status}");

                        ws.Cell(row, 3).Value = status;           // ✅ Column C → Status (e.g., PAID/ACTIVE)
                        ws.Cell(row, 6).Value = rawResponse;      // ✅ Column F → Raw Response

                        string userId = null;

                        // 🟩 If not UNPOSTED, extract platformUser > userId
                        if (!string.Equals(status, "UNPOSTED", StringComparison.OrdinalIgnoreCase)) {
                            try {
                                var obj = JObject.Parse(rawResponse);
                                userId = obj["platformUser"]?["userID"]?.ToString();
                                ws.Cell(row, 4).Value = userId ?? "N/A"; // ✅ Column D → User ID
                            }
                            catch {
                                ws.Cell(row, 4).Value = "ParseError";
                            }
                        } else {
                            ws.Cell(row, 4).Value = ""; // Blank if UNPOSTED
                        }

                        // 🟧 Column E → JSON Message
                        string safeUserId = string.IsNullOrEmpty(userId) ? "N/A" : userId;
                        string jsonMessage = $"{{\"policyNumber\":\"{policyNumber}\",\"message\":\"Cash is used by {safeUserId}\"}}";
                        ws.Cell(row, 5).Value = jsonMessage; // ✅ Column E
                    } else {
                        Console.WriteLine($"Row {row}: No policy number found.");
                    }
                }

                Console.WriteLine("Saving as new file...");
                workbook.SaveAs(outputPath);
            }

            Console.WriteLine($"✅ Done! Updated file saved at: {outputPath}");
        }
        catch (Exception ex) {
            Console.WriteLine("Error: " + ex.Message);
        }
    }

    private static async Task<string> GetToken() {
        using (var client = new HttpClient()) {
            var json = $"{{\"clientId\":\"{clientId}\",\"secretKey\":\"{secretKey}\"}}";
            var content = new StringContent(json, Encoding.UTF8, "application/json");

            var response = await client.PostAsync(authUrl, content);
            if (!response.IsSuccessStatusCode)
                return null;

            var body = await response.Content.ReadAsStringAsync();
            var obj = JObject.Parse(body);

            // adjust if token is nested (example: obj["data"]["token"])
            return obj["token"]?.ToString();
        }
    }

    private static async Task<(string Status, string RawResponse)> GetPolicyStatus(string token, string policyNumber) {
        using (var client = new HttpClient()) {
            client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);
            var response = await client.GetAsync(string.Format(policyUrl, policyNumber));

            if (!response.IsSuccessStatusCode)
                return ("UNPOSTED", $"HTTP {response.StatusCode}");

            var body = await response.Content.ReadAsStringAsync();
            var obj = JObject.Parse(body);

            string paymentStatus = obj["paymentStatus"]?.ToString();
            string status = obj["status"]?.ToString();
            string combinedStatus = $"{paymentStatus}/{status}";

            return (combinedStatus, body);
        }
    }
}
