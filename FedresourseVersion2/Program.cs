using ClosedXML.Excel;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Interactions;
using OpenQA.Selenium.Support.UI;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Threading;

class Program
{
    private static List<Trade> allTrades = new List<Trade>();
    private static string excelFilePath = "TradesData.xlsx";
    private static HashSet<string> processedTradeNumbers = new HashSet<string>();
    private static HashSet<string> processedLotIdentifiers = new HashSet<string>();
    private static int counter = 0;
    private static string logFilePath = "scraper_log.txt";
    private static int saveThreshold = 2; // Сохранять каждые 5 записей

    static void Main()
    {
        LogMessage("=== Запуск программы ===");

        try
        {
            InitializeExcelFile();
            LoadProcessedData();

            var options = new ChromeOptions();
            options.AddArguments(
                "--disable-blink-features=AutomationControlled",
                "--disable-extensions",
                "--disable-notifications"
            );

            string main_link = "https://fedresurs.ru/biddings?searchString=%D0%97%D0%B5%D0%BC%D0%B5%D0%BB%D1%8C%D0%BD%D1%8B%D0%B5%20%D1%83%D1%87%D0%B0%D1%81%D1%82%D0%BA%D0%B8&tradeType=all&price=null&tradePeriod=null&bankrupt=null&onlyAvailableToParticipate=true&regionNumber=all&limit=15";

            using (var driver = new ChromeDriver(options))
            {
                var js = (IJavaScriptExecutor)driver;
                driver.Manage().Timeouts().ImplicitWait = TimeSpan.FromSeconds(10);
                driver.Navigate().GoToUrl(main_link);
                LogMessage("Главная страница загружена");

                string mainWindow = driver.CurrentWindowHandle;
                var wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));

                while (true)
                {
                    try
                    {
                        // Прокрутка и загрузка дополнительных торгов
                        js.ExecuteScript("window.scrollBy(0, 2000)");
                        Thread.Sleep(2000);
                        TryClickLoadMoreButton(driver, js);

                        // Получение списка всех доступных торгов
                        var auctions = driver.FindElements(By.CssSelector("bidding-search-tab-card.u-card-result_mb"));
                        LogMessage($"Найдено торгов на странице: {auctions.Count}");

                        foreach (var auction in auctions)
                        {
                            string tradeNumber = "";
                            try
                            {
                                var tradeNumberElement = auction.FindElement(By.CssSelector("div.number-wrapper > div.number > span"));
                                tradeNumber = tradeNumberElement.Text.Trim();
                                LogMessage($"Обработка торга: {tradeNumber}");

                                if (processedTradeNumbers.Contains(tradeNumber))
                                {
                                    LogMessage($"Торг {tradeNumber} уже обработан, пропускаем");
                                    continue;
                                }

                                // Открытие торга в новой вкладке
                                OpenAuctionInNewTab(driver, auction);
                                Thread.Sleep(2000);

                                // Переключение на новую вкладку
                                SwitchToNewTab(driver, mainWindow);
                                Thread.Sleep(2000);

                                // Парсинг основных данных торга
                                Trade tradeData = ParseGeneralTradeData(driver);
                                tradeData.trade_number = tradeNumber;

                                // Обработка лотов
                                List<Trade> processedLots = ProcessAuction(driver, js, tradeData);
                                LogMessage($"Для торга {tradeNumber} найдено {processedLots.Count} лотов");

                                if (processedLots.Count > 0)
                                {
                                    allTrades.AddRange(processedLots);
                                    processedTradeNumbers.Add(tradeNumber);
                                    counter += processedLots.Count;

                                    // Периодическое сохранение данных
                                    if (counter % saveThreshold == 0)
                                    {
                                        SaveDataToExcel(allTrades);
                                        SaveProcessedData();
                                        LogMessage($"Промежуточное сохранение. Всего обработано: {counter}");
                                    }
                                }

                                // Закрытие вкладки с торгом
                                driver.Close();
                                driver.SwitchTo().Window(mainWindow);
                                Thread.Sleep(1500);
                            }
                            catch (Exception ex)
                            {
                                LogMessage($"Ошибка при обработке торга {tradeNumber}: {ex.Message}");
                                LogMessage(ex.StackTrace);
                                TryReturnToMainWindow(driver, mainWindow);
                            }
                        }

                        // Пауза перед следующей итерацией
                        Thread.Sleep(5000);
                    }
                    catch (Exception ex)
                    {
                        LogMessage($"Ошибка в основном цикле: {ex.Message}");
                        TryReturnToMainWindow(driver, mainWindow);
                    }
                }
            }
        }
        catch (Exception ex)
        {
            LogMessage($"Критическая ошибка: {ex.Message}");
            LogMessage(ex.StackTrace);
        }
        finally
        {
            // Финализация - сохранение оставшихся данных
            SaveDataToExcel(allTrades);
            SaveProcessedData();
            LogMessage($"=== Завершение работы программы. Всего обработано записей: {counter} ===");
        }
    }

    private static void LogMessage(string message)
    {
        string logMessage = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} - {message}";
        Console.WriteLine(logMessage);
        File.AppendAllText(logFilePath, logMessage + Environment.NewLine);
    }

    private static void SaveProcessedData()
    {
        try
        {
            File.WriteAllLines("processed_trades.txt", processedTradeNumbers);
            File.WriteAllLines("processed_lots.txt", processedLotIdentifiers);
            LogMessage($"Сохранено {processedTradeNumbers.Count} торгов и {processedLotIdentifiers.Count} лотов");
        }
        catch (Exception ex)
        {
            LogMessage($"Ошибка при сохранении списка обработанных данных: {ex.Message}");
        }
    }

    private static void LoadProcessedData()
    {
        if (File.Exists("processed_trades.txt"))
        {
            try
            {
                processedTradeNumbers = new HashSet<string>(File.ReadAllLines("processed_trades.txt"));
                LogMessage($"Загружено {processedTradeNumbers.Count} ранее обработанных торгов");
            }
            catch (Exception ex)
            {
                LogMessage($"Ошибка при загрузке списка торгов: {ex.Message}");
            }
        }

        if (File.Exists("processed_lots.txt"))
        {
            try
            {
                processedLotIdentifiers = new HashSet<string>(File.ReadAllLines("processed_lots.txt"));
                LogMessage($"Загружено {processedLotIdentifiers.Count} ранее обработанных лотов");
            }
            catch (Exception ex)
            {
                LogMessage($"Ошибка при загрузке списка лотов: {ex.Message}");
            }
        }
    }

    private static void TryClickLoadMoreButton(IWebDriver driver, IJavaScriptExecutor js)
    {
        try
        {
            var loadMoreButtons = driver.FindElements(By.CssSelector("body > fedresurs-app > app-standard-layout > div > bidding-search > div.u-form-item.u-form-item__wrapper_r-height > div > loader > div:nth-child(1) > bidding-search-result > el-tab-panel > div.tab-content > el-tab.selected > div > biddings-search-tab > loader > div.load-info > div"));
            foreach (var button in loadMoreButtons)
            {
                if (button.Displayed && button.Enabled)
                {
                    js.ExecuteScript("arguments[0].scrollIntoView(true);", button);
                    Thread.Sleep(1000);
                    button.Click();
                    LogMessage("Нажата кнопка 'Загрузить еще'");
                    Thread.Sleep(3000);
                }
            }
        }
        catch
        {
            // Игнорируем ошибки, если кнопка не найдена
        }
    }

    private static void OpenAuctionInNewTab(IWebDriver driver, IWebElement auction)
    {
        try
        {
            var auctionLink = auction.FindElement(By.CssSelector("el-info-link a"));
            new Actions(driver)
                .KeyDown(Keys.Control)
                .Click(auctionLink)
                .KeyUp(Keys.Control)
                .Build()
                .Perform();
            LogMessage("Торг открыт в новой вкладке");
        }
        catch (Exception ex)
        {
            LogMessage($"Ошибка при открытии торга в новой вкладке: {ex.Message}");
            throw;
        }
    }

    public static List<Trade> ProcessAuction(IWebDriver driver, IJavaScriptExecutor js, Trade generalTradeData)
    {
        List<Trade> result = new List<Trade>();

        try
        {
            var lotElements = driver.FindElements(By.CssSelector("bidding-lot-card"));
            LogMessage($"Найдено лотов: {lotElements.Count}");

            if (lotElements.Count == 1)
            {
                Trade lotData = ParseSingleLotData(driver);
                var combined = CombineTradeAndLotData(generalTradeData, lotData);

                string lotIdentifier = $"{combined.trade_number}_{combined.lot_number}";

                if (!processedLotIdentifiers.Contains(lotIdentifier))
                {
                    result.Add(combined);
                    processedLotIdentifiers.Add(lotIdentifier);
                    LogMessage($"Добавлен лот: {lotIdentifier}");
                }
                else
                {
                    LogMessage($"Лот уже обработан: {lotIdentifier}");
                }
            }
            else if (lotElements.Count > 1)
            {
                var button_area = driver.FindElement(By.CssSelector("body > fedresurs-app > app-standard-layout > div > bidding-item > div > bidding-card > div > div.information-content > bidding-card-lots"));
                var fullInfoTab = button_area.FindElement(By.TagName("a"));
                fullInfoTab.Click();
                Thread.Sleep(2000);

                List<Trade> allLots = ParseLotData(driver);
                foreach (var lot in allLots)
                {
                    var combined = CombineTradeAndLotData(generalTradeData, lot);
                    string lotIdentifier = $"{combined.trade_number}_{combined.lot_number}";

                    if (!processedLotIdentifiers.Contains(lotIdentifier))
                    {
                        result.Add(combined);
                        processedLotIdentifiers.Add(lotIdentifier);
                        LogMessage($"Добавлен лот: {lotIdentifier}");
                    }
                    else
                    {
                        LogMessage($"Лот уже обработан: {lotIdentifier}");
                    }
                }

                var biddingTab = driver.FindElement(By.CssSelector("el-tab[title='Торги']"));
                biddingTab.Click();
                Thread.Sleep(2000);
            }
        }
        catch (Exception ex)
        {
            LogMessage($"Ошибка при обработке лотов: {ex.Message}");
        }

        return result;
    }

    public static void SwitchToNewTab(IWebDriver driver, string mainWindow)
    {
        try
        {
            foreach (string window in driver.WindowHandles)
            {
                if (window != mainWindow)
                {
                    driver.SwitchTo().Window(window);
                    LogMessage("Переключено на новую вкладку");
                    break;
                }
            }
        }
        catch (Exception ex)
        {
            LogMessage($"Ошибка при переключении на новую вкладку: {ex.Message}");
            throw;
        }
    }

    public static void TryReturnToMainWindow(IWebDriver driver, string mainWindow)
    {
        try
        {
            foreach (string window in driver.WindowHandles)
            {
                if (window != mainWindow)
                {
                    driver.SwitchTo().Window(window);
                    driver.Close();
                }
            }
            driver.SwitchTo().Window(mainWindow);
            LogMessage("Возврат на главное окно");
        }
        catch (Exception ex)
        {
            LogMessage($"Ошибка при возврате на главное окно: {ex.Message}");
        }
    }

    public static Trade ParseGeneralTradeData(IWebDriver driver)
    {
        Trade trade = new Trade();

        try { trade.trade_number = driver.FindElement(By.CssSelector("body > fedresurs-app > app-standard-layout > div > bidding-item > div > bidding-item-header > div > div > div.headertext")).Text.Trim(); }
        catch { LogMessage("Не удалось получить номер торгов"); }

        try
        {
            var infoItems = driver.FindElements(By.CssSelector("body > fedresurs-app > app-standard-layout > div > bidding-item > div > bidding-card > div > div.information-content > bidding-card-main > information-page-item > div > skeleton-loader > div > div"));

            foreach (var item in infoItems)
            {
                try
                {
                    var label = item.FindElement(By.CssSelector("div.info-item-name")).Text.Trim();
                    var valueElement = item.FindElement(By.CssSelector("div.info-item-value"));

                    switch (label)
                    {
                        case "Объявление о торгах":
                            trade.bidding_announcement = valueElement.Text.Trim();
                            break;
                        case "Вид торгов":
                            trade.type_of_bidding = valueElement.Text.Trim();
                            break;
                        case "Прием заявок":
                            trade.acceptance_of_applications = valueElement.Text.Trim();
                            break;
                        case "Период проведения торгов":
                            trade.bidding_period = valueElement.Text.Trim();
                            break;
                        case "Торговая площадка":
                            try
                            {
                                var platformLink = valueElement.FindElement(By.CssSelector("div.tradeplace-url a"));
                                trade.trading_platform = platformLink.GetAttribute("href");
                            }
                            catch { trade.trading_platform = valueElement.Text.Trim(); }
                            break;
                        case "Организатор торгов":
                            try
                            {
                                trade.organizer_of_auction = valueElement.FindElement(By.CssSelector("business-entity-info > div > div > div > div.company-name")).Text.Trim();
                                trade.INN_Organizer_of_auction = valueElement.FindElement(By.CssSelector("business-entity-info > div > div > div > div.company-identifiers > div:nth-child(1) > div.company-identifier-item-value")).Text.Trim();
                                trade.OGRN_Organizer_of_auction = valueElement.FindElement(By.CssSelector("business-entity-info > div > div > div > div.company-identifiers > div:nth-child(2) > div.company-identifier-item-value")).Text.Trim();
                            }
                            catch { LogMessage("Не удалось полностью распарсить организатора торгов"); }
                            break;
                        case "Арбитражный управляющий":
                            try
                            {
                                trade.arbitration_Manager = valueElement.FindElement(By.CssSelector("business-entity-info > div > div > div > div.company-name")).Text.Trim();
                            }
                            catch { LogMessage("Не удалось получить арбитражного управляющего"); }
                            break;
                        case "Должник":
                            try
                            {
                                trade.debtor = valueElement.FindElement(By.CssSelector("business-entity-info > div > div > div > div.company-name")).Text.Trim();
                                trade.INN_debtor = valueElement.FindElement(By.CssSelector("business-entity-info > div > div > div > div.company-identifiers > div:nth-child(1) > div.company-identifier-item-value")).Text.Trim();
                            }
                            catch { LogMessage("Не удалось полностью распарсить должника"); }
                            break;
                        case "Номер дела":
                            trade.case_number = valueElement.Text.Trim();
                            break;
                    }
                }
                catch { /* Пропускаем ошибки парсинга отдельных элементов */ }
            }
        }
        catch (Exception ex)
        {
            LogMessage($"Ошибка при парсинге основной информации: {ex.Message}");
        }

        return trade;
    }

    public static List<Trade> ParseLotData(IWebDriver driver)
    {
        List<Trade> lotsData = new List<Trade>();

        try
        {
            var lotCards = driver.FindElements(By.CssSelector("bidding-lot-card"));
            LogMessage($"Найдено лотов для парсинга: {lotCards.Count}");

            for (int i = 0; i < lotCards.Count; i++)
            {
                Trade lot = new Trade();
                int lotIndex = i + 1;

                try
                {
                    var lotCard = lotCards[i];

                    try { lot.lot_number = lotCard.FindElement(By.CssSelector("div.lot-item-header-name")).Text.Trim(); }
                    catch { LogMessage($"Не удалось получить номер лота #{lotIndex}"); }

                    try { lot.status_lo = lotCard.FindElement(By.CssSelector("div.lot-item-status")).Text.Trim(); }
                    catch { LogMessage($"Не удалось получить статус лота #{lotIndex}"); }

                    try
                    {
                        var priceText = lotCard.FindElement(By.CssSelector("div.lot-item-description > div:nth-child(1) div.info-item-value")).Text
                            .Replace(" ", "").Replace("₽", "").Replace(",", ".");
                        if (decimal.TryParse(priceText, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal price))
                        {
                            lot.start_price = price;
                        }
                    }
                    catch { LogMessage($"Не удалось получить стартовую цену лота #{lotIndex}"); }

                    try { lot.auction_step = lotCard.FindElement(By.CssSelector("div.lot-item-description > div:nth-child(2) div.info-item-value")).Text.Trim(); }
                    catch { LogMessage($"Не удалось получить шаг аукциона лота #{lotIndex}"); }

                    try { lot.deposit = lotCard.FindElement(By.CssSelector("div.lot-item-description > div:nth-child(3) div.info-item-value")).Text.Trim(); }
                    catch { LogMessage($"Не удалось получить депозит лота #{lotIndex}"); }

                    try { lot.description = lotCard.FindElement(By.CssSelector("div.lot-item-tradeobject text-expand-block")).Text.Trim(); }
                    catch { LogMessage($"Не удалось получить описание лота #{lotIndex}"); }

                    lotsData.Add(lot);
                    LogMessage($"Успешно распарсен лот #{lotIndex}: {lot.lot_number}");
                }
                catch (Exception ex)
                {
                    LogMessage($"Ошибка при парсинге лота #{i + 1}: {ex.Message}");
                }
            }
        }
        catch (Exception ex)
        {
            LogMessage($"Ошибка при парсинге лотов: {ex.Message}");
        }

        return lotsData;
    }

    public static Trade ParseSingleLotData(IWebDriver driver)
    {
        Trade lotData = new Trade();

        try { lotData.lot_number = driver.FindElement(By.CssSelector("body > fedresurs-app > app-standard-layout > div > bidding-item > div > bidding-card > div > div.information-content > bidding-card-lots > information-page-item > div > skeleton-loader > div > bidding-lot-card > div > div > div.lot-item-header > div.lot-item-header-name")).Text.Trim(); }
        catch { LogMessage("Не удалось получить номер лота"); }

        try { lotData.status_lo = driver.FindElement(By.CssSelector("body > fedresurs-app > app-standard-layout > div > bidding-item > div > bidding-card > div > div.information-content > bidding-card-lots > information-page-item > div > skeleton-loader > div > bidding-lot-card > div > div > div.lot-item-header > div.lot-item-status")).Text.Trim(); }
        catch { LogMessage("Не удалось получить статус лота"); }

        try
        {
            var priceText = driver.FindElement(By.CssSelector("body > fedresurs-app > app-standard-layout > div > bidding-item > div > bidding-card > div > div.information-content > bidding-card-lots > information-page-item > div > skeleton-loader > div > bidding-lot-card > div > div > div.lot-item-description > div:nth-child(1) > div.info-item-value")).Text
                .Replace(" ", "").Replace("₽", "").Replace(",", ".");
            if (decimal.TryParse(priceText, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal price))
            {
                lotData.start_price = price;
            }
        }
        catch { LogMessage("Не удалось получить стартовую цену лота"); }

        try { lotData.auction_step = driver.FindElement(By.CssSelector("body > fedresurs-app > app-standard-layout > div > bidding-item > div > bidding-card > div > div.information-content > bidding-card-lots > information-page-item > div > skeleton-loader > div > bidding-lot-card > div > div > div.lot-item-description > div:nth-child(2) > div.info-item-value")).Text.Trim(); }
        catch { LogMessage("Не удалось получить шаг аукциона лота"); }

        try { lotData.deposit = driver.FindElement(By.CssSelector("body > fedresurs-app > app-standard-layout > div > bidding-item > div > bidding-card > div > div.information-content > bidding-card-lots > information-page-item > div > skeleton-loader > div > bidding-lot-card > div > div > div.lot-item-description > div:nth-child(3) > div.info-item-value")).Text.Trim(); }
        catch { LogMessage("Не удалось получить депозит лота"); }

        try { lotData.description = driver.FindElement(By.CssSelector("#textId1 > div")).Text.Trim(); }
        catch { LogMessage("Не удалось получить описание лота"); }

        return lotData;
    }

    public static void InitializeExcelFile()
    {
        try
        {
            if (!File.Exists(excelFilePath))
            {
                using (var workbook = new XLWorkbook())
                {
                    var worksheet = workbook.Worksheets.Add("Trades");

                    string[] headers = {
                        "Номер торгов", "Объявление о торгах", "Вид торгов", "Прием заявок",
                        "Период проведения торгов", "Торговая площадка", "Организатор торгов",
                        "ИНН организатора", "ОГРН организатора", "Арбитражный управляющий", "Должник",
                        "ИНН должника", "Номер дела", "Номер лота", "Статус лота",
                        "Стартовая цена", "Шаг аукциона", "Депозит", "Описание"
                    };

                    for (int i = 0; i < headers.Length; i++)
                    {
                        worksheet.Cell(1, i + 1).Value = headers[i];
                        worksheet.Cell(1, i + 1).Style.Font.Bold = true;
                    }

                    workbook.SaveAs(excelFilePath);
                    LogMessage("Excel файл инициализирован");
                }
            }
        }
        catch (Exception ex)
        {
            LogMessage($"Ошибка при инициализации Excel файла: {ex.Message}");
        }
    }

    public static void SaveDataToExcel(List<Trade> trades)
    {
        try
        {
            bool fileExists = File.Exists(excelFilePath);

            using (var workbook = fileExists ? new XLWorkbook(excelFilePath) : new XLWorkbook())
            {
                var worksheet = fileExists ? workbook.Worksheet("Trades") : workbook.Worksheets.Add("Trades");
                int row = fileExists ? worksheet.LastRowUsed()?.RowNumber() + 1 ?? 2 : 2;
                int newRecords = 0;

                // Загружаем существующие идентификаторы лотов
                var existingLotIdentifiers = new HashSet<string>();
                if (fileExists && row > 2)
                {
                    for (int r = 2; r < row; r++)
                    {
                        string tradeNum = worksheet.Cell(r, 1).GetString();
                        string lotNum = worksheet.Cell(r, 14).GetString();
                        existingLotIdentifiers.Add($"{tradeNum}_{lotNum}");
                    }
                }

                foreach (var trade in trades)
                {
                    string lotIdentifier = $"{trade.trade_number}_{trade.lot_number}";

                    if (!existingLotIdentifiers.Contains(lotIdentifier))
                    {
                        worksheet.Cell(row, 1).Value = trade.trade_number;
                        worksheet.Cell(row, 2).Value = trade.bidding_announcement;
                        worksheet.Cell(row, 3).Value = trade.type_of_bidding;
                        worksheet.Cell(row, 4).Value = trade.acceptance_of_applications;
                        worksheet.Cell(row, 5).Value = trade.bidding_period;
                        worksheet.Cell(row, 6).Value = trade.trading_platform;
                        worksheet.Cell(row, 7).Value = trade.organizer_of_auction;
                        worksheet.Cell(row, 8).Value = trade.INN_Organizer_of_auction;
                        worksheet.Cell(row, 9).Value = trade.OGRN_Organizer_of_auction;
                        worksheet.Cell(row, 10).Value = trade.arbitration_Manager;
                        worksheet.Cell(row, 11).Value = trade.debtor;
                        worksheet.Cell(row, 12).Value = trade.INN_debtor;
                        worksheet.Cell(row, 13).Value = trade.case_number;
                        worksheet.Cell(row, 14).Value = trade.lot_number;
                        worksheet.Cell(row, 15).Value = trade.status_lo;
                        worksheet.Cell(row, 16).Value = trade.start_price;
                        worksheet.Cell(row, 17).Value = trade.auction_step;
                        worksheet.Cell(row, 18).Value = trade.deposit;
                        worksheet.Cell(row, 19).Value = trade.description;

                        row++;
                        newRecords++;
                        existingLotIdentifiers.Add(lotIdentifier);
                    }
                }

                if (newRecords > 0)
                {
                    worksheet.Columns().AdjustToContents();
                    workbook.SaveAs(excelFilePath);
                    LogMessage($"Добавлено {newRecords} новых записей в Excel. Всего записей: {row - 2}");
                }
                else
                {
                    LogMessage("Новых записей для сохранения не найдено");
                }
            }
        }
        catch (Exception ex)
        {
            LogMessage($"Ошибка при сохранении в Excel: {ex.Message}");
        }
    }

    public static Trade CombineTradeAndLotData(Trade tradeData, Trade lotData)
    {
        return new Trade
        {
            trade_number = tradeData.trade_number,
            bidding_announcement = tradeData.bidding_announcement,
            type_of_bidding = tradeData.type_of_bidding,
            acceptance_of_applications = tradeData.acceptance_of_applications,
            bidding_period = tradeData.bidding_period,
            trading_platform = tradeData.trading_platform,
            organizer_of_auction = tradeData.organizer_of_auction,
            INN_Organizer_of_auction = tradeData.INN_Organizer_of_auction,
            OGRN_Organizer_of_auction = tradeData.OGRN_Organizer_of_auction,
            arbitration_Manager = tradeData.arbitration_Manager,
            debtor = tradeData.debtor,
            INN_debtor = tradeData.INN_debtor,
            case_number = tradeData.case_number,
            lot_number = lotData.lot_number,
            status_lo = lotData.status_lo,
            start_price = lotData.start_price,
            auction_step = lotData.auction_step,
            deposit = lotData.deposit,
            description = lotData.description
        };
    }
}

public class Trade
{
    public string trade_number { get; set; } = "-";
    public string bidding_announcement { get; set; } = "-";
    public string type_of_bidding { get; set; } = "-";
    public string acceptance_of_applications { get; set; } = "-";
    public string bidding_period { get; set; } = "-";
    public string trading_platform { get; set; } = "-";
    public string organizer_of_auction { get; set; } = "-";
    public string INN_Organizer_of_auction { get; set; } = "-";
    public string OGRN_Organizer_of_auction { get; set; } = "-";
    public string arbitration_Manager { get; set; } = "-";
    public string debtor { get; set; } = "-";
    public string INN_debtor { get; set; } = "-";
    public string case_number { get; set; } = "-";
    public string lot_number { get; set; } = "-";
    public string status_lo { get; set; } = "-";
    public decimal? start_price { get; set; }
    public string auction_step { get; set; } = "-";
    public string deposit { get; set; } = "-";
    public string description { get; set; } = "-";
}