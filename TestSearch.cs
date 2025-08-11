using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using NUnit.Framework;
using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;

namespace TestWeb
{
    [TestFixture]
    class TestSearch
    {
        private IWebDriver driver;
        private string url = "http://localhost:8838"; // Cập nhật URL của bạn
        private static string testDataFile = @"D:\Nam3\BDCLPM\ĐBCLPM.xlsx"; // File test case
        private static string resultFile = @"D:\Nam3\BDCLPM\Executed.xlsx";   // File lưu kết quả

        [SetUp]
        public void SetUp()
        {
            driver = new ChromeDriver();
            driver.Manage().Window.Maximize();
        }
        [TearDown]
        public void TearDown()
        {
            Thread.Sleep(5000);
            driver.Quit();
        }
        public string[] GetTestData(string sheetname, string startCell)
        {
            if (!File.Exists(testDataFile))
                throw new FileNotFoundException($"Không tìm thấy file: {testDataFile}");

            int numberOfStartCell = int.Parse(new string(startCell.Where(Char.IsDigit).ToArray()));
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            using (var package = new ExcelPackage(new FileInfo(testDataFile)))
            {
                var worksheet = package.Workbook.Worksheets[sheetname];
                if (worksheet == null)
                    throw new Exception($"Không tìm thấy sheet {sheetname} trong file Excel.");

                int rowCount = numberOfStartCell; // Số dòng cần lấy
                string[] values = new string[rowCount];

                for (int i = 0; i < rowCount; i++)
                {
                    int rowIndex = numberOfStartCell + i; // Đảm bảo đúng dòng trong Excel
                    values[i] = worksheet.Cells[$"E{rowIndex}"].Value?.ToString() ?? "";
                }

                return values;
            }
        }
        public void WriteTestResultToExcel(string testCaseName, string result, string message)
        {
            FileInfo fileInfo = new FileInfo(resultFile);
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            using (var package = new ExcelPackage(fileInfo))
            {
                // 🔹 Chọn đúng sheet (đổi tên nếu cần)
                string sheetName = "Executed_Search"; // Hoặc Executed_DangNhap nếu test đăng nhập
                ExcelWorksheet worksheet = package.Workbook.Worksheets[sheetName]
                                           ?? package.Workbook.Worksheets.Add(sheetName);

                // 🔹 Tìm hàng trống đầu tiên
                int rowIndex = worksheet.Dimension?.Rows + 1 ?? 2;

                // 🔹 Ghi dữ liệu vào Excel
                worksheet.Cells[rowIndex, 1].Value = testCaseName;
                worksheet.Cells[rowIndex, 2].Value = result;
                worksheet.Cells[rowIndex, 3].Value = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                worksheet.Cells[rowIndex, 4].Value = message;

                package.Save();
            }
        }

        [Test]
        public void Test_Search_NotExistProduct()
        {
            string[] val = GetTestData("TimKiem_TestCase", "E4");
            string searchkey = (string)val[0];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                // Nhập từ khóa vào ô tìm kiếm
                IWebElement input = driver.FindElement(By.Id("txtkeyword"));
                input.SendKeys(searchkey);
                //Click tìm kiếm
                driver.FindElement(By.ClassName("glyphicon-search")).Click();
                //Kiểm tra kết quả hiển thị 
                Assert.IsTrue(driver.PageSource.Contains("Không có sản phẩm nào"), "Có sản phẩm");
                // Ghi kết quả PASS vào Excel
                WriteTestResultToExcel("Test_Search_NotExistProduct", "PASS", "Không hiển thị sản phẩm");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Search_NotExistProduct", "FAIL", ex.Message);
                throw new Exception(searchkey, ex);
            }
        }
        
        [Test]
        public void Test_Search_Null()
        {
            string[] val = GetTestData("TimKiem_TestCase", "E5");
            string searchkey = (string)val[0];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                // Nhập từ khóa vào ô tìm kiếm
                IWebElement input = driver.FindElement(By.Id("txtkeyword"));
                input.SendKeys(searchkey);
                input.SendKeys(Keys.Control + " ");
                //Click tìm kiếm
                driver.FindElement(By.ClassName("glyphicon-search")).Click();
                //Kiểm tra kết quả hiển thị 
                IList<IWebElement> products = driver.FindElements(By.CssSelector(".product-main"));
                Assert.IsTrue(products.Count > 0, "Không có sản phẩm nào hiển thị!");
                // Ghi kết quả PASS vào Excel
                WriteTestResultToExcel("Test_Search_Null", "PASS", "Hiển thị tất cả sản phẩm");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Search_Null", "FAIL", ex.Message);
                throw new Exception(searchkey, ex);
            }
        }
        
        [Test]
        public void Test_Search_Inconsonant()
        {
            string[] val = GetTestData("TimKiem_TestCase", "E6");
            string searchkey = (string)val[0];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                // Nhập từ khóa vào ô tìm kiếm
                IWebElement input = driver.FindElement(By.Id("txtkeyword"));
                input.SendKeys(searchkey);
                //Click tìm kiếm
                driver.FindElement(By.ClassName("glyphicon-search")).Click();
                //Kiểm tra kết quả hiển thị 
                Assert.IsTrue(driver.PageSource.Contains("Không có sản phẩm nào"), "Có sản phẩm");
                // Ghi kết quả PASS vào Excel
                WriteTestResultToExcel("Test_Search_Inconsonant", "PASS", "Không hiển thị sản phẩm nào");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Search_Inconsonant", "FAIL", ex.Message);
                throw new Exception(searchkey, ex);
            }
        }
        
        [Test]
        public void Test_Search_ExistProduct()
        {
            string[] val = GetTestData("TimKiem_TestCase", "E7");
            string searchkey = (string)val[0];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);

            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");

                // Nhập từ khóa vào ô tìm kiếm
                IWebElement input = driver.FindElement(By.Id("txtkeyword")); // Sửa lỗi khoảng trắng
                input.Clear(); // Xóa text mặc định "Search" trước khi nhập
                input.SendKeys(searchkey);

                // Click tìm kiếm
                driver.FindElement(By.ClassName("glyphicon-search")).Click();

                // Chờ đến khi sản phẩm hiển thị (tối đa 10 giây)
                wait.Until(d => d.FindElements(By.CssSelector(".product-main")).Count > 0 || d.PageSource.Contains("Không tìm thấy sản phẩm nào"));

                // Kiểm tra số lượng sản phẩm hiển thị
                IList<IWebElement> products = driver.FindElements(By.CssSelector(".product-main"));
                bool isProductDisplayed = products.Count > 0;

                Assert.IsTrue(isProductDisplayed, "Không có sản phẩm nào hiển thị!");

                // Ghi kết quả PASS vào Excel nếu tìm thấy sản phẩm
                WriteTestResultToExcel("Test_Search_ExistProduct", "PASS", "Hiển thị sản phẩm");

            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Search_ExistProduct", "FAIL", ex.Message);
                throw new Exception(searchkey, ex);
            }
        }
        
        [Test]
        public void Test_Search_LongKey()
        {
            string[] val = GetTestData("TimKiem_TestCase", "E8");
            string searchkey = (string)val[0];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                // Nhập từ khóa vào ô tìm kiếm
                IWebElement input = driver.FindElement(By.Id("txtkeyword"));
                input.SendKeys(searchkey);
                //Click tìm kiếm
                driver.FindElement(By.ClassName("glyphicon-search")).Click();
                //Kiểm tra kết quả hiển thị 
                Assert.IsTrue(driver.PageSource.Contains("Không có sản phẩm nào"), "Có sản phẩm");
                // Ghi kết quả PASS vào Excel
                WriteTestResultToExcel("Test_Search_LongKey", "PASS", "Không hiển thị sản phẩm nào");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Search_Longkey", "FAIL", ex.Message);
                throw new Exception(searchkey, ex);
            }
        }
        
        [Test]
        public void Test_Search_HalfKey()
        {
            string[] val = GetTestData("TimKiem_TestCase", "E9");
            string searchkey = (string)val[0];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);

            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");

                // Nhập từ khóa vào ô tìm kiếm
                IWebElement input = driver.FindElement(By.Id("txtkeyword")); // Sửa lỗi khoảng trắng
                input.SendKeys(searchkey);

                // Click tìm kiếm
                driver.FindElement(By.ClassName("glyphicon-search")).Click();

                // Chờ đến khi sản phẩm hiển thị (tối đa 10 giây)
                wait.Until(d => d.FindElements(By.CssSelector(".product-main")).Count > 0 || d.PageSource.Contains("Không tìm thấy sản phẩm nào"));

                // Kiểm tra số lượng sản phẩm hiển thị
                IList<IWebElement> products = driver.FindElements(By.CssSelector(".product-main"));
                bool isProductDisplayed = products.Count > 0;

                Assert.IsTrue(isProductDisplayed, "Không có sản phẩm nào hiển thị!");

                // Ghi kết quả PASS vào Excel nếu tìm thấy sản phẩm
                WriteTestResultToExcel("Test_Search_HalfKey", "PASS", "Hiển thị sản phẩm");

            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Search_HalfKey", "FAIL", ex.Message);
                throw new Exception(searchkey, ex);
            }
        }
        
        [Test]
        public void Test_Search_NoPunctuation()
        {
            string[] val = GetTestData("TimKiem_TestCase", "E10");
            string searchkey = (string)val[0];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));

            driver.Navigate().GoToUrl(url);

            try
            {
                //  Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");

                // Chờ hộp tìm kiếm xuất hiện và nhập từ khóa
                IWebElement input = wait.Until(d => d.FindElement(By.Id("txtkeyword")));
                input.Clear();
                input.SendKeys(searchkey);

                //  Click tìm kiếm
                IWebElement searchButton = wait.Until(d => d.FindElement(By.ClassName("glyphicon-search")));
                searchButton.Click();

                //  Chờ hiển thị thông báo "Không có sản phẩm nào"
                IWebElement noProductMessage = wait.Until(d => d.FindElement(By.XPath("//span[contains(text(),'Không có sản phẩm nào')]")));

                if (noProductMessage.Displayed)
                {
                    WriteTestResultToExcel("Test_Search_NoPunctuation", "PASS", "Không có sản phẩm nào ");
                }
                else
                {
                    WriteTestResultToExcel("Test_Search_NoPunctuation", "FAIL", "Không hiển thị thông báo 'Không có sản phẩm nào'");
                    Assert.Fail("Không hiển thị thông báo 'Không có sản phẩm nào'!");
                }
            }
            catch (NoSuchElementException)
            {
                // Nếu không tìm thấy thẻ <span>, nghĩa là test FAIL vì vẫn có sản phẩm
                WriteTestResultToExcel("Test_Search_NoPunctuation", "FAIL", "Tìm thấy sản phẩm (sai)");
                Assert.Fail("Tìm thấy sản phẩm khi không mong muốn!");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Test_Search_NoPunctuation", "FAIL", ex.Message);
                throw new Exception(searchkey, ex);
            }
        }

        [Test]
        public void Test_Search_SpecialCharacter()
        {
            string[] val = GetTestData("TimKiem_TestCase", "E11");
            string searchkey = (string)val[0];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));

            driver.Navigate().GoToUrl(url);

            try
            {
                // 🏠 Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");

                // 🔎 Nhập từ khóa vào ô tìm kiếm
                IWebElement input = wait.Until(d => d.FindElement(By.Id("txtkeyword")));
                input.Clear();
                input.SendKeys(searchkey);

                // 🖱️ Click tìm kiếm
                IWebElement searchButton = wait.Until(d => d.FindElement(By.ClassName("glyphicon-search")));
                searchButton.Click();

                // ⏳ Chờ hiển thị kết quả hoặc thông báo "Không có sản phẩm nào"
                bool isNoProductDisplayed = wait.Until(d => d.PageSource.Contains("Không có sản phẩm nào"));

                // ✅ Nếu không có sản phẩm → PASS
                if (isNoProductDisplayed)
                {
                    WriteTestResultToExcel("Test_Search_SpecialCharacter", "PASS", "Không hiển thị sản phẩm");
                }
                else
                {
                    WriteTestResultToExcel("Test_Search_SpecialCharacter", "FAIL", "Tìm thấy sản phẩm");
                    Assert.Fail("Có sản phẩm được hiển thị khi tìm với ký tự đặc biệt!");
                }
            }
            catch (WebDriverTimeoutException)
            {
                // Nếu timeout, nghĩa là test FAIL
                WriteTestResultToExcel("Test_Search_SpecialCharacter", "FAIL", "Timeout khi tìm kiếm");
                Assert.Fail("Không xác định được kết quả tìm kiếm!");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Search_SpecialCharacter", "FAIL", ex.Message);
                throw new Exception(searchkey, ex);
            }
        }
        
        [Test]
        public void Test_Search_Number()
        {
            string[] val = GetTestData("TimKiem_TestCase", "E12");
            string searchkey = (string)val[0];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);

            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");

                // Nhập từ khóa vào ô tìm kiếm
                IWebElement input = driver.FindElement(By.Id("txtkeyword")); // Sửa lỗi khoảng trắng
                input.Clear(); // Xóa text mặc định "Search" trước khi nhập
                input.SendKeys(searchkey);

                // Click tìm kiếm
                driver.FindElement(By.ClassName("glyphicon-search")).Click();

                // Chờ đến khi sản phẩm hiển thị (tối đa 10 giây)
                wait.Until(d => d.FindElements(By.CssSelector(".product-main")).Count > 0 || d.PageSource.Contains("Không tìm thấy sản phẩm nào"));

                // Kiểm tra số lượng sản phẩm hiển thị
                IList<IWebElement> products = driver.FindElements(By.CssSelector(".product-main"));
                bool isProductDisplayed = products.Count > 0;

                Assert.IsTrue(isProductDisplayed, "Không có sản phẩm nào hiển thị!");

                // Ghi kết quả PASS vào Excel nếu tìm thấy sản phẩm
                WriteTestResultToExcel("Test_Search_Number", "PASS", "Hiển thị sản phẩm");

            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Search_Number", "FAIL", ex.Message);
                throw new Exception(searchkey, ex);
            }
        }
        
        [Test]
        public void Test_Search_NoSpace()
        {
            string[] val = GetTestData("TimKiem_TestCase", "E13");
            string searchkey = (string)val[0];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));

            driver.Navigate().GoToUrl(url);

            try
            {
                //  Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");

                // Chờ hộp tìm kiếm xuất hiện và nhập từ khóa
                IWebElement input = wait.Until(d => d.FindElement(By.Id("txtkeyword")));
                input.Clear();
                input.SendKeys(searchkey);

                //  Click tìm kiếm
                IWebElement searchButton = wait.Until(d => d.FindElement(By.ClassName("glyphicon-search")));
                searchButton.Click();

                //  Chờ hiển thị thông báo "Không có sản phẩm nào"
                IWebElement noProductMessage = wait.Until(d => d.FindElement(By.XPath("//span[contains(text(),'Không có sản phẩm nào')]")));

                if (noProductMessage.Displayed)
                {
                    WriteTestResultToExcel("Test_Search_NoPunctuation", "PASS", "Không có sản phẩm nào ");
                }
                else
                {
                    WriteTestResultToExcel("Test_Search_NoPunctuation", "FAIL", "Không hiển thị thông báo 'Không có sản phẩm nào'");
                    Assert.Fail("Không hiển thị thông báo 'Không có sản phẩm nào'!");
                }
            }
            catch (NoSuchElementException)
            {
                // Nếu không tìm thấy thẻ <span>, nghĩa là test FAIL vì vẫn có sản phẩm
                WriteTestResultToExcel("Test_Search_NoPunctuation", "FAIL", "Tìm thấy sản phẩm ");
                Assert.Fail("Tìm thấy sản phẩm khi không mong muốn!");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Test_Search_NoPunctuation", "FAIL", ex.Message);
                throw new Exception(searchkey, ex);
            }
        }
    }
}
