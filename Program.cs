using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using Microsoft.Extensions.Configuration;
using OfficeOpenXml;
using SAPB1ConsoleApp.Infrastructure;
using SAPB1ConsoleApp.Models;

namespace SAPB1ConsoleApp
{
    class Program
    {
        private const string DefaultNewBusinessPartnerFile = "new-business-partner.json";
        private const string DefaultOutputFile = "generated-business-partners.xlsx";

        static void Main(string[] args)
        {
            var configuration = new ConfigurationBuilder()
                .SetBasePath(Directory.GetCurrentDirectory())
                .AddJsonFile("appsettings.json", optional: false, reloadOnChange: false)
                .Build();

            var companyDatabases = configuration.GetSection("CompanyDatabases").Get<List<CompanyDatabaseConfig>>();
            if (companyDatabases == null || companyDatabases.Count == 0)
            {
                Console.WriteLine("No company databases found in appsettings.json.");
                return;
            }

            var timeoutSeconds = configuration.GetValue<int>("SqlCommandTimeoutSeconds", 30);
            var repository = new SqlBusinessPartnerRepository(timeoutSeconds);

            var newBusinessPartners = LoadNewBusinessPartnerRequests(args);
            if (newBusinessPartners.Count > 0)
            {
                ProcessNewBusinessPartnerRequests(newBusinessPartners, companyDatabases, repository);
                return;
            }

            var allPartners = new List<BusinessPartner>();

            foreach (var dbConfig in companyDatabases)
            {
                if (!dbConfig.Active)
                {
                    Console.WriteLine($"Skipping inactive company DB '{dbConfig.Name}'.");
                    continue;
                }

                Console.WriteLine($"Reading Business Partners from '{dbConfig.Name}' ({dbConfig.Environment})...");
                try
                {
                    var partners = repository.GetBusinessPartners(dbConfig).ToList();
                    allPartners.AddRange(partners);
                    Console.WriteLine($"Found {partners.Count} business partners in '{dbConfig.Name}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error reading '{dbConfig.Name}': {ex.Message}");
                }
            }

            Console.WriteLine();
            Console.WriteLine("=== Business Partner Summary ===");
            Console.WriteLine($"Total records loaded: {allPartners.Count}");
            Console.WriteLine();

            foreach (var bp in allPartners)
            {
                Console.WriteLine($"[{bp.CompanyDatabase}] {bp.CardCode} | {bp.CardName} | {bp.CardType} | TaxId={bp.TaxId} | Country={bp.Country} | Email={bp.Email}");
            }
        }

        private static List<NewBusinessPartnerRequest> LoadNewBusinessPartnerRequests(string[] args)
        {
            var inputPath = args.Length > 0 ? args[0] : null;
            if (string.IsNullOrWhiteSpace(inputPath))
            {
                if (File.Exists(DefaultNewBusinessPartnerFile))
                {
                    inputPath = DefaultNewBusinessPartnerFile;
                }
                else
                {
                    var defaultExcelFile = Path.ChangeExtension(DefaultNewBusinessPartnerFile, ".xlsx");
                    if (File.Exists(defaultExcelFile))
                    {
                        inputPath = defaultExcelFile;
                    }
                }
            }

            if (string.IsNullOrWhiteSpace(inputPath) || !File.Exists(inputPath))
            {
                return new List<NewBusinessPartnerRequest>();
            }

            try
            {
                var extension = Path.GetExtension(inputPath).ToLowerInvariant();
                return extension switch
                {
                    ".xlsx" => LoadNewBusinessPartnerRequestsFromExcel(inputPath),
                    ".json" => LoadNewBusinessPartnerRequestsFromJson(inputPath),
                    _ => LoadNewBusinessPartnerRequestsFromJson(inputPath)
                };
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Could not read '{inputPath}': {ex.Message}");
                return new List<NewBusinessPartnerRequest>();
            }
        }

        private static List<NewBusinessPartnerRequest> LoadNewBusinessPartnerRequestsFromJson(string inputPath)
        {
            var json = File.ReadAllText(inputPath);
            return JsonSerializer.Deserialize<List<NewBusinessPartnerRequest>>(json, new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true
            }) ?? new List<NewBusinessPartnerRequest>();
        }

        private static List<NewBusinessPartnerRequest> LoadNewBusinessPartnerRequestsFromExcel(string inputPath)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            using var package = new ExcelPackage(new FileInfo(inputPath));
            var worksheet = package.Workbook.Worksheets.FirstOrDefault();
            if (worksheet == null || worksheet.Dimension == null)
            {
                return new List<NewBusinessPartnerRequest>();
            }

            var headerMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (var col = 1; col <= worksheet.Dimension.Columns; col++)
            {
                var header = worksheet.Cells[1, col].Text.Trim();
                if (!string.IsNullOrEmpty(header))
                {
                    headerMap[header] = col;
                }
            }

            var requests = new List<NewBusinessPartnerRequest>();
            for (var row = 2; row <= worksheet.Dimension.Rows; row++)
            {
                var request = new NewBusinessPartnerRequest
                {
                    CompanyDatabase = GetWorksheetValue(worksheet, headerMap, row, "CompanyDatabase"),
                    BPType = GetWorksheetValue(worksheet, headerMap, row, "BPType"),
                    CardName = GetWorksheetValue(worksheet, headerMap, row, "CardName"),
                    CardType = GetWorksheetValue(worksheet, headerMap, row, "CardType"),
                    TaxId = GetWorksheetValue(worksheet, headerMap, row, "TaxId"),
                    Currency = GetWorksheetValue(worksheet, headerMap, row, "Currency"),
                    PaymentTerms = GetWorksheetValue(worksheet, headerMap, row, "PaymentTerms"),
                    PymntGroup = GetWorksheetValue(worksheet, headerMap, row, "PymntGroup"),
                    Address = GetWorksheetValue(worksheet, headerMap, row, "Address"),
                    Country = GetWorksheetValue(worksheet, headerMap, row, "Country"),
                    Phone = GetWorksheetValue(worksheet, headerMap, row, "Phone"),
                    Email = GetWorksheetValue(worksheet, headerMap, row, "Email"),
                    MCode = GetWorksheetValue(worksheet, headerMap, row, "MCode"),
                    EmployeeSurname = GetWorksheetValue(worksheet, headerMap, row, "EmployeeSurname")
                };

                if (string.IsNullOrWhiteSpace(request.CompanyDatabase) && string.IsNullOrWhiteSpace(request.CardName))
                {
                    continue;
                }

                requests.Add(request);
            }

            return requests;
        }

        private static string GetWorksheetValue(ExcelWorksheet worksheet, Dictionary<string, int> headerMap, int row, string header)
        {
            return headerMap.TryGetValue(header, out var col)
                ? worksheet.Cells[row, col].Text?.Trim() ?? string.Empty
                : string.Empty;
        }

        private static void ProcessNewBusinessPartnerRequests(List<NewBusinessPartnerRequest> requests, List<CompanyDatabaseConfig> companyDatabases, SqlBusinessPartnerRepository repository)
        {
            var outputPath = DefaultOutputFile;
            var results = new List<NewBusinessPartnerResult>();

            foreach (var request in requests)
            {
                var result = new NewBusinessPartnerResult
                {
                    CompanyDatabase = request.CompanyDatabase,
                    BPType = request.BPType,
                    CardCode = string.Empty,
                    CardName = request.CardName,
                    CardType = request.CardType,
                    TaxId = request.TaxId,
                    Currency = request.Currency,
                    PaymentTerms = request.PaymentTerms,
                    PymntGroup = request.PymntGroup,
                    Address = request.Address,
                    Country = request.Country,
                    Phone = request.Phone,
                    Email = request.Email
                };

                var targetDb = ResolveTargetDatabase(request, companyDatabases);
                if (targetDb == null)
                {
                    result.Status = "Skipped";
                    result.DuplicateReason = $"Target database '{request.CompanyDatabase}' not found.";
                    results.Add(result);
                    continue;
                }

                if (!targetDb.Active)
                {
                    result.Status = "Skipped";
                    result.DuplicateReason = $"Target database '{targetDb.Name}' is not active.";
                    results.Add(result);
                    continue;
                }

                List<BusinessPartner> existingPartners;
                try
                {
                    existingPartners = repository.GetBusinessPartners(targetDb).ToList();
                }
                catch (Exception ex)
                {
                    result.Status = "Error";
                    result.DuplicateReason = $"Could not load existing partners: {ex.Message}";
                    results.Add(result);
                    continue;
                }

                if (repository.TryFindDuplicatePartner(request, existingPartners, out var existingPartner, out var reason))
                {
                    result.CardCode = existingPartner?.CardCode ?? string.Empty;
                    result.Status = "Duplicate";
                    result.DuplicateReason = reason;
                    results.Add(result);
                    continue;
                }

                result.CardCode = repository.GenerateCardCode(request, existingPartners);
                result.Status = "Ready";
                result.DuplicateReason = "No duplicate found.";
                results.Add(result);
            }

            WriteExcelReport(outputPath, results);
            Console.WriteLine($"Generated Excel output to '{outputPath}' with {results.Count} row(s).");
        }

        private static void WriteExcelReport(string outputPath, List<NewBusinessPartnerResult> results)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            using var package = new ExcelPackage();
            var worksheet = package.Workbook.Worksheets.Add("NewBusinessPartners");

            var headers = new[]
            {
                "CompanyDatabase",
                "BPType",
                "CardCode",
                "CardName",
                "CardType",
                "TaxId",
                "Currency",
                "PaymentTerms",
                "PymntGroup",
                "Address",
                "Country",
                "Phone",
                "Email",
                "Status",
                "DuplicateReason"
            };

            for (var i = 0; i < headers.Length; i++)
            {
                worksheet.Cells[1, i + 1].Value = headers[i];
            }

            for (var rowIndex = 0; rowIndex < results.Count; rowIndex++)
            {
                var result = results[rowIndex];
                var row = rowIndex + 2;
                worksheet.Cells[row, 1].Value = result.CompanyDatabase;
                worksheet.Cells[row, 2].Value = result.BPType;
                worksheet.Cells[row, 3].Value = result.CardCode;
                worksheet.Cells[row, 4].Value = result.CardName;
                worksheet.Cells[row, 5].Value = result.CardType;
                worksheet.Cells[row, 6].Value = result.TaxId;
                worksheet.Cells[row, 7].Value = result.Currency;
                worksheet.Cells[row, 8].Value = result.PaymentTerms;
                worksheet.Cells[row, 9].Value = result.PymntGroup;
                worksheet.Cells[row, 10].Value = result.Address;
                worksheet.Cells[row, 11].Value = result.Country;
                worksheet.Cells[row, 12].Value = result.Phone;
                worksheet.Cells[row, 13].Value = result.Email;
                worksheet.Cells[row, 14].Value = result.Status;
                worksheet.Cells[row, 15].Value = result.DuplicateReason;
            }

            worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();
            package.SaveAs(new FileInfo(outputPath));
        }

        private static CompanyDatabaseConfig? ResolveTargetDatabase(NewBusinessPartnerRequest request, List<CompanyDatabaseConfig> configs)
        {
            if (!string.IsNullOrWhiteSpace(request.CompanyDatabase))
            {
                return configs.FirstOrDefault(c => string.Equals(c.Name, request.CompanyDatabase, StringComparison.OrdinalIgnoreCase));
            }

            return configs.Count == 1 ? configs[0] : configs.FirstOrDefault(c => c.Active);
        }
    }
}
