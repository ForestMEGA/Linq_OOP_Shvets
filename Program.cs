using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;

namespace Linq_OOP_Shvets
{
    class Program
    {
        static void Main(string[] args)
        {
            Console.OutputEncoding = System.Text.Encoding.UTF8;

            string xlsxPath = FindFile("results_2010.xlsx");
            string csvPath = FindFile("results.csv") ?? FindFile("results_2010.csv");

            List<FootballGame> games;

            if (xlsxPath != null)
            {
                games = LoadFromXlsx(xlsxPath);
            }
            else if (csvPath != null)
            {
                games = LoadFromCsv(csvPath);
            }
            else
            {
                Console.WriteLine("Поклади файл results_2010.xlsx у папку проєкту!");
                return;
            }

            Console.WriteLine($"Test value = {games.Count}.\n");

            PrintQuery(1, games.Where(g => g.Country == "Ukraine" && g.Date.Year == 2012));

            PrintQuery(2, games.Where(g => g.Tournament == "Friendly"
                                        && (g.Home_team == "Italy" || g.Away_team == "Italy")
                                        && g.Date.Year >= 2020));

            PrintQuery(3, games.Where(g => g.Home_team == "France"
                                        && g.Country == "France"
                                        && g.Date.Year == 2021
                                        && g.Tournament == "FIFA World Cup qualification"
                                        && g.Home_score == g.Away_score));

            PrintQuery(4, games.Where(g => g.Date.Year >= 2018 && g.Date.Year <= 2020
                                        && ((g.Home_team == "Germany" && g.Home_score < g.Away_score)
                                         || (g.Away_team == "Germany" && g.Away_score < g.Home_score))));

            PrintQuery(5, games.Where(g => g.Tournament == "UEFA Euro qualification"
                                        && g.Country == "Ukraine"
                                        && ((g.Home_team == "Ukraine" && g.Home_score > g.Away_score)
                                         || (g.Away_team == "Ukraine" && g.Away_score > g.Home_score))));

            PrintQuery(6, games.Where(g => g.Tournament == "FIFA World Cup"
                                        && g.Country == "Qatar"
                                        && g.Date >= new DateTime(2022, 12, 9))
                               .OrderByDescending(g => g.Date));

            PrintQuery(7, games.Where(g => g.Tournament == "UEFA Euro qualification"
                                        && g.Date.Year == 2023
                                        && g.Away_team == "Ukraine"
                                        && g.Away_score > g.Home_score
                                        && g.Away_score >= 3));

            PrintQuery(8, games.Where(g => g.Tournament == "UEFA Euro" && g.Date.Year == 2012 && g.Country == "Ukraine")
                               .Select(g => $"{g.Date.Year} {g.Home_team} - {g.Away_team}, Goals: {g.Home_score + g.Away_score}"));

            PrintQuery(9, games.Where(g => g.Tournament == "UEFA Nations League" && g.Date.Year == 2023 && g.Date.Month == 6)
                               .Select(g => $"{g.Date.Year} {g.Home_team}-{g.Away_team}, Result for team1: " +
                                            (g.Home_score > g.Away_score ? "Win" : (g.Home_score < g.Away_score ? "Loss" : "Draw"))));

            PrintQuery(10, games.Where(g => g.Tournament == "Gold Cup"
                                         && g.Country == "United States"
                                         && g.Date >= new DateTime(2023, 7, 2)
                                         && g.Date <= new DateTime(2023, 7, 4)));

            PrintQuery(11, games.Select(g => g.Country)
                                .Distinct()
                                .OrderBy(c => c)
                                .Take(10));

            PrintQuery(12, games.Where(g => g.Date.Year == 2022)
                                .GroupBy(g => g.Tournament)
                                .Select(grp => new { Tournament = grp.Key, Count = grp.Count() })
                                .OrderByDescending(x => x.Count)
                                .Take(4)
                                .Select(x => $"{x.Tournament} - {x.Count}"));

            PrintQuery(13, games.Where(g => g.Neutral)
                                .GroupBy(g => g.Country)
                                .Select(grp => new { Country = grp.Key, Count = grp.Count() })
                                .OrderByDescending(x => x.Count)
                                .Take(3)
                                .Select(x => $"{x.Country} - {x.Count}"));

            PrintQuery(14, games.GroupBy(g => g.Tournament)
                                .Select(grp => new { Tournament = grp.Key, AvgGoals = grp.Average(g => g.Home_score + g.Away_score) })
                                .OrderByDescending(x => x.AvgGoals)
                                .Take(5)
                                .Select(x => $"{x.Tournament} - {x.AvgGoals:F2}"));

            PrintQuery(15, games.GroupBy(g => g.Country)
                                .Where(grp => grp.Count() == 1)
                                .OrderBy(grp => grp.Key)
                                .Take(5)
                                .Select(grp => $"{grp.Key} - {grp.Count()}"));
        }

        static string FindFile(string fileName)
        {
            string dir = AppDomain.CurrentDomain.BaseDirectory;
            for (int i = 0; i < 6; i++)
            {
                if (dir == null) break;
                string full = Path.Combine(dir, fileName);
                if (File.Exists(full)) return full;
                dir = Directory.GetParent(dir)?.FullName;
            }
            return null;
        }

        static List<FootballGame> LoadFromXlsx(string path)
        {
            var list = new List<FootballGame>();
            using var archive = ZipFile.OpenRead(path);

            var sharedStrings = new List<string>();
            var ssEntry = archive.GetEntry("xl/sharedStrings.xml");
            if (ssEntry != null)
            {
                using var ssStream = ssEntry.Open();
                var ssDoc = XDocument.Load(ssStream);
                XNamespace ns = ssDoc.Root.Name.Namespace;
                foreach (var si in ssDoc.Descendants(ns + "si"))
                {
                    sharedStrings.Add(string.Concat(si.Descendants(ns + "t").Select(t => t.Value)));
                }
            }

            var sheetEntry = archive.GetEntry("xl/worksheets/sheet1.xml");
            if (sheetEntry == null) return list;

            using var sheetStream = sheetEntry.Open();
            var sheetDoc = XDocument.Load(sheetStream);
            XNamespace sns = sheetDoc.Root.Name.Namespace;

            var rows = sheetDoc.Descendants(sns + "row").Skip(1);
            foreach (var row in rows)
            {
                var values = new string[9];
                foreach (var c in row.Descendants(sns + "c"))
                {
                    string cellRef = c.Attribute("r")?.Value ?? "";
                    int colIndex = GetColumnIndex(cellRef);
                    if (colIndex < 0 || colIndex >= 9) continue;

                    string type = c.Attribute("t")?.Value;
                    string rawVal = c.Element(sns + "v")?.Value ?? "";

                    if (type == "s" && int.TryParse(rawVal, out int ssIdx) && ssIdx < sharedStrings.Count)
                        values[colIndex] = sharedStrings[ssIdx];
                    else if (type == "inlineStr")
                        values[colIndex] = string.Concat(c.Descendants(sns + "t").Select(t => t.Value));
                    else
                        values[colIndex] = rawVal;
                }

                if (string.IsNullOrWhiteSpace(values[0])) continue;

                DateTime date;
                if (double.TryParse(values[0], NumberStyles.Any, CultureInfo.InvariantCulture, out double oaDate))
                    date = DateTime.FromOADate(oaDate);
                else if (!DateTime.TryParse(values[0], CultureInfo.InvariantCulture, DateTimeStyles.None, out date))
                    continue;

                int.TryParse(values[3], NumberStyles.Any, CultureInfo.InvariantCulture, out int homeScore);
                int.TryParse(values[4], NumberStyles.Any, CultureInfo.InvariantCulture, out int awayScore);
                bool neutral = values[8] == "1" || values[8]?.Equals("true", StringComparison.OrdinalIgnoreCase) == true;

                list.Add(new FootballGame
                {
                    Date = date,
                    Home_team = values[1] ?? "",
                    Away_team = values[2] ?? "",
                    Home_score = homeScore,
                    Away_score = awayScore,
                    Tournament = values[5] ?? "",
                    City = values[6] ?? "",
                    Country = values[7] ?? "",
                    Neutral = neutral
                });
            }

            return list;
        }

        static int GetColumnIndex(string cellRef)
        {
            int col = 0;
            foreach (char ch in cellRef)
            {
                if (char.IsLetter(ch))
                    col = col * 26 + (char.ToUpper(ch) - 'A' + 1);
                else
                    break;
            }
            return col - 1;
        }

        static List<FootballGame> LoadFromCsv(string path)
        {
            var list = new List<FootballGame>();
            string[] lines = File.ReadAllLines(path);
            if (lines.Length < 2) return list;

            char separator = lines[0].Contains(';') ? ';' : ',';

            for (int i = 1; i < lines.Length; i++)
            {
                if (string.IsNullOrWhiteSpace(lines[i])) continue;
                string[] parts = lines[i].Split(separator);
                if (parts.Length < 9) continue;
                if (!DateTime.TryParse(parts[0].Trim(), CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date) &&
                !DateTime.TryParse(parts[0].Trim(), new CultureInfo("uk-UA"), DateTimeStyles.None, out date))
                    continue;
                int.TryParse(parts[3].Trim(), out int homeScore);
                int.TryParse(parts[4].Trim(), out int awayScore);
                bool neutral = parts[8].Trim() == "1" || parts[8].Trim().Equals("true", StringComparison.OrdinalIgnoreCase);
                list.Add(new FootballGame
                {
                    Date = date,
                    Home_team = parts[1].Trim(),
                    Away_team = parts[2].Trim(),
                    Home_score = homeScore,
                    Away_score = awayScore,
                    Tournament = parts[5].Trim(),
                    City = parts[6].Trim(),
                    Country = parts[7].Trim(),
                    Neutral = neutral
                });
            }
            return list;
        }
        static void PrintQuery(int number, IEnumerable results)
        {
            Console.WriteLine($"QUERY {number} ");
            foreach (var item in results)
            {
                Console.WriteLine(item);
            }
            Console.WriteLine();
        }
    }
}