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
    class TestLogin
    {
        private IWebDriver driver;
        private string url = "http://localhost:8838"; 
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
        public string[] GetTestData(string sheetname, string startCell, string endCell)
        {
            if (!File.Exists(testDataFile))
                throw new FileNotFoundException($"Không tìm thấy file: {testDataFile}");

            int numberOfStartCell = int.Parse(new string(startCell.Where(Char.IsDigit).ToArray()));
            int numberOfEndCell = int.Parse(new string(endCell.Where(Char.IsDigit).ToArray()));

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            using (var package = new ExcelPackage(new FileInfo(testDataFile)))
            {
                var worksheet = package.Workbook.Worksheets[sheetname];
                if (worksheet == null)
                    throw new Exception($"Không tìm thấy sheet {sheetname} trong file Excel.");

                int rowCount = numberOfEndCell - numberOfStartCell + 1; // Số dòng cần lấy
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
                //Chọn đúng sheet (đổi tên nếu cần)
                string sheetName = "Executed_DangNhap"; // Hoặc Executed_DangNhap nếu test đăng nhập
                ExcelWorksheet worksheet = package.Workbook.Worksheets[sheetName]
                ?? package.Workbook.Worksheets.Add(sheetName);
                //Tìm hàng trống đầu tiên
                int rowIndex = worksheet.Dimension?.Rows + 1 ?? 2;
                //Ghi dữ liệu vào Excel
                worksheet.Cells[rowIndex, 1].Value = testCaseName;
                worksheet.Cells[rowIndex, 2].Value = result;
                worksheet.Cells[rowIndex, 3].Value = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                worksheet.Cells[rowIndex, 4].Value = message;
                package.Save();
            }
        }
        [Test]
        public void Login_WhenCredentialsAreCorrect()
        {
            string[] val = GetTestData("DangNhap_Testcase", "E53","E54");
            string Username = (string)val[0];
             string Pass = (string)val[1];

            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                // Click Login 
                IWebElement signInLink = driver.FindElement(By.LinkText("Sign In"));
                signInLink.Click();
                //Xác nhận hiển thị tiêu đề account
                IWebElement accountHeader = driver.FindElement(By.TagName("h2"));
                Assert.IsTrue(accountHeader.Displayed, "Tiêu đề ACCOUNT không được hiển thị!");
                //Nhập liệu
                driver.FindElement(By.Name("UserName")).SendKeys(Username);
                driver.FindElement(By.Name("PassWord")).SendKeys(Pass);
                //Click Login
                IWebElement loginButton = driver.FindElement(By.XPath("//input[@type='submit' and @value='Login']"));
                loginButton.Click();
                //Kiểm tra thông báo chào mừng
                IWebElement welcometext= driver.FindElement(By.XPath("//a[contains(text(),'Welcome: ')]"));
                Assert.IsTrue(welcometext.Displayed, "Thông báo chào mừng không được hiển thị!");
                WriteTestResultToExcel("Login_Success_WhenCredentialsAreCorrect", "PASS", "Đăng Nhập thành công");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Login_Success_WhenCredentialsAreCorrect", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Login_WhenPasswordIsIncorrect()
        {
            string[] val = GetTestData("DangNhap_Testcase", "E55", "E56");
            string Username = (string)val[0];
            string Pass = (string)val[1];

            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                // Click Login 
                IWebElement signInLink = driver.FindElement(By.LinkText("Sign In"));
                signInLink.Click();
                //Xác nhận hiển thị tiêu đề account
                IWebElement accountHeader = driver.FindElement(By.TagName("h2"));
                Assert.IsTrue(accountHeader.Displayed, "Tiêu đề ACCOUNT không được hiển thị!");
                //Nhập liệu
                driver.FindElement(By.Name("UserName")).SendKeys(Username);
                driver.FindElement(By.Name("PassWord")).SendKeys(Pass);
                //Click Login
                IWebElement loginButton = driver.FindElement(By.XPath("//input[@type='submit' and @value='Login']"));
                loginButton.Click();
                //Kiểm tra thông báo lỗi
                IWebElement errorMsg = driver.FindElement(By.XPath("//p[contains(text(),'Mật khẩu không đúng')]"));
                Assert.AreEqual("Mật khẩu không đúng", errorMsg.Text, "Thông báo lỗi không đúng!");
                WriteTestResultToExcel("Login_Fail_WhenPasswordIsIncorrect", "PASS", "Có thông báo sai mật khẩu");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Login_WhenPasswordIsIncorrect", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Login_EmptyPass()
        {
            string[] val = GetTestData("DangNhap_Testcase", "E53", "E54");
            string Username = (string)val[0];
            string Pass = (string)val[1];

            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                Pass = "";
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                // Click Login 
                IWebElement signInLink = driver.FindElement(By.LinkText("Sign In"));
                signInLink.Click();
                //Xác nhận hiển thị tiêu đề account
                IWebElement accountHeader = driver.FindElement(By.TagName("h2"));
                Assert.IsTrue(accountHeader.Displayed, "Tiêu đề ACCOUNT không được hiển thị!");
                //Nhập liệu
                driver.FindElement(By.Name("UserName")).SendKeys(Username);
                driver.FindElement(By.Name("PassWord")).SendKeys(Pass);
                //Click Login
                IWebElement loginButton = driver.FindElement(By.XPath("//input[@type='submit' and @value='Login']"));
                loginButton.Click();
                //Kiểm tra thông báo lỗi
                IWebElement passwordField = driver.FindElement(By.Name("PassWord")); 
                Assert.IsTrue(passwordField.GetAttribute("validationMessage").Contains("Please fill out this field"), "Trường PassWord không hiển thị lỗi!");
                WriteTestResultToExcel("Login_EmptyPass", "PASS", "Có yêu cầu nhập Mật Khẩu");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Login_EmptyPass", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Login_NotExistUser()
        {
            string[] val = GetTestData("DangNhap_Testcase", "E57", "E58");
            string Username = (string)val[0];
            string Pass = (string)val[1];

            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                // Click Login 
                IWebElement signInLink = driver.FindElement(By.LinkText("Sign In"));
                signInLink.Click();
                //Xác nhận hiển thị tiêu đề account
                IWebElement accountHeader = driver.FindElement(By.TagName("h2"));
                Assert.IsTrue(accountHeader.Displayed, "Tiêu đề ACCOUNT không được hiển thị!");
                //Nhập liệu
                driver.FindElement(By.Name("UserName")).SendKeys(Username);
                driver.FindElement(By.Name("PassWord")).SendKeys(Pass);
                //Click Login
                IWebElement loginButton = driver.FindElement(By.XPath("//input[@type='submit' and @value='Login']"));
                loginButton.Click();
                //Kiểm tra thông báo lỗi
                IWebElement errorMsg = driver.FindElement(By.XPath("//p[@style='color:#f00']"));
                Assert.AreEqual("Tài khoản không tồn tại", errorMsg.Text, "Thông báo lỗi không đúng!");
                WriteTestResultToExcel("Login_NotExistUser", "PASS", "Có Thông báo tài khoản không tồn tại");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Login_NotExistUser", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Login_EmptyUsername()
        {
            string[] val = GetTestData("DangNhap_Testcase", "E53", "E54");
            string Username = (string)val[0];
            string Pass = (string)val[1];

            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                Username = "";
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                // Click Login 
                IWebElement signInLink = driver.FindElement(By.LinkText("Sign In"));
                signInLink.Click();
                //Xác nhận hiển thị tiêu đề account
                IWebElement accountHeader = driver.FindElement(By.TagName("h2"));
                Assert.IsTrue(accountHeader.Displayed, "Tiêu đề ACCOUNT không được hiển thị!");
                //Nhập liệu
                driver.FindElement(By.Name("UserName")).SendKeys(Username);
                driver.FindElement(By.Name("PassWord")).SendKeys(Pass);
                //Click Login
                IWebElement loginButton = driver.FindElement(By.XPath("//input[@type='submit' and @value='Login']"));
                loginButton.Click();
                //Kiểm tra thông báo lỗi
                IWebElement UsernameField = driver.FindElement(By.Name("UserName"));
                Assert.IsTrue(UsernameField.GetAttribute("validationMessage").Contains("Please fill out this field"), "Trường UserName không hiển thị lỗi!");
                WriteTestResultToExcel("Login_EmptyUsername", "PASS", "Có yêu cầu nhập Username");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Login_EmptyUsername", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Login_EmptyAll()
        {
            string[] val = GetTestData("DangNhap_Testcase", "E53", "E54");
            string Username = (string)val[0];
            string Pass = (string)val[1];

            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                Username = "";
                Pass = "";
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                // Click Login 
                IWebElement signInLink = driver.FindElement(By.LinkText("Sign In"));
                signInLink.Click();
                //Xác nhận hiển thị tiêu đề account
                IWebElement accountHeader = driver.FindElement(By.TagName("h2"));
                Assert.IsTrue(accountHeader.Displayed, "Tiêu đề ACCOUNT không được hiển thị!");
                //Nhập liệu
                driver.FindElement(By.Name("UserName")).SendKeys(Username);
                driver.FindElement(By.Name("PassWord")).SendKeys(Pass);
                //Click Login
                IWebElement loginButton = driver.FindElement(By.XPath("//input[@type='submit' and @value='Login']"));
                loginButton.Click();
                //Kiểm tra thông báo lỗi
                IWebElement UsernameField = driver.FindElement(By.Name("UserName"));
                Assert.IsTrue(UsernameField.GetAttribute("validationMessage").Contains("Please fill out this field"), "Trường UserName không hiển thị lỗi!");
                IWebElement passwordField = driver.FindElement(By.Name("PassWord"));
                Assert.IsTrue(passwordField.GetAttribute("validationMessage").Contains("Please fill out this field"), "Trường PassWord không hiển thị lỗi!");
                WriteTestResultToExcel("Login_EmptyUsername", "PASS", "Có yêu cầu nhập ");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Login_EmptyUsername", "FAIL", ex.Message);
            }
        }
    }
}
