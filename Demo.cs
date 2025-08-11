using NUnit.Framework;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using System;
using System.IO;
using OfficeOpenXml;
using System.Threading;
using OpenQA.Selenium.Support.UI;
using System.Linq;

namespace TestWeb
{
    [TestFixture]
    public class RegisterTest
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
        /// <summary>
        /// Đọc dữ liệu từ file Excel (cột E từ hàng 13 đến 21)
        /// </summary>
        /// <returns>Mảng dữ liệu test case</returns>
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

        /// <summary>
        /// Kiểm thử đăng ký với dữ liệu từ Excel
        /// </summary>
        [Test]
        public void Test_Register_Success()
        {
            string[] val = GetTestData("DangNhap_Testcase", "E4", "E12");
            string firstName = (string)val[0],
                lastName = (string)val[1],
                address = (string)val[2],
                email = (string)val[3],
                phone = (string)val[4],
                account = (string)val[5],
                password = (string)val[6],
                confirmPassword = (string)val[7];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Nhấn vào Sign Up
                wait.Until(d => d.FindElement(By.LinkText("Sign Up"))).Click();
                // Kiểm tra trang đăng ký hiển thị
                Assert.IsTrue(driver.PageSource.Contains("REGISTER"), "Không tìm thấy 'REGISTER' trong trang!");
                // Điền form đăng ký
                driver.FindElement(By.Name("FirstName")).SendKeys(firstName);
                driver.FindElement(By.Name("LastName")).SendKeys(lastName);
                driver.FindElement(By.Name("Address")).SendKeys(address);
                driver.FindElement(By.Name("Email")).SendKeys(email);
                driver.FindElement(By.Name("Phone")).SendKeys(phone);
                driver.FindElement(By.Name("Account")).SendKeys(account);
                driver.FindElement(By.Name("Password")).SendKeys(password);
                driver.FindElement(By.Name("ResetPassword")).SendKeys(confirmPassword);
                driver.FindElement(By.XPath("//input[@value='Nam']")).Click();
                // Nhấn nút Submit
                driver.FindElement(By.Id("btnSubmit")).Click();
                string pageUrl = driver.Url;
                Assert.That((driver.FindElement(By.XPath("/html/body/div[5]/div/form/div[1]/strong")).Text).Contains("Chúc mừng bạn!"), "Tài khoản đã tồn tại.");
                // Ghi kết quả PASS vào Excel
                WriteTestResultToExcel("Test_Register", "PASS", "Đăng ký thành công");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Register", "FAIL", ex.Message);
                Assert.Fail("Test thất bại: " + ex.Message);
            }
        }
        [Test]
        public void Test_RegisTer_Null() 
        {
            string[] val = GetTestData("DangNhap_Testcase", "E13", "E21");
            string firstName = (string)val[0],
                lastName = (string)val[1],
                address = (string)val[2],
                email = (string)val[3],
                phone = (string)val[4],
                account = (string)val[5],
                password = (string)val[6],
                confirmPassword = (string)val[7];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            //truy Cập trang web
            driver.Navigate().GoToUrl(url);
            try
            {
                // Truy cập trang đăng ký
                driver.Navigate().GoToUrl(url);
                wait.Until(d => d.FindElement(By.LinkText("Sign Up"))).Click();

                // Kiểm tra trang có hiển thị "REGISTER"
                Assert.IsTrue(driver.PageSource.Contains("REGISTER"), "Không tìm thấy 'REGISTER' trên trang!");

                // Danh sách các trường cần kiểm tra
                string[] fieldNames = { "FirstName", "LastName", "Address", "Email", "Phone", "Account", "Password", "ResetPassword" };

                // Kiểm tra từng trường có hiển thị lỗi không
                foreach (var field in fieldNames)
                {
                    var element = driver.FindElement(By.Name(field));
                    Assert.IsTrue(element.GetAttribute("validationMessage").Contains("Please fill out this field"),
                        $"Trường {field} không hiển thị lỗi khi bỏ trống!");
                }

                // Nhấn Submit
                driver.FindElement(By.Id("btnSubmit")).Click();
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Register_Null", "FAIL", ex.Message);
                Assert.Fail("Fail: " + ex.Message);
            }
        }
        [Test]
        public void Test_Register_InvalidEmail()
        {
            string[] val = GetTestData("DangNhap_Testcase", "E22", "E29");
            string firstName = (string)val[0],
                lastName = (string)val[1],
                address = (string)val[2],
                email = (string)val[3],
                phone = (string)val[4],
                account = (string)val[5],
                password = (string)val[6],
                confirmPassword = (string)val[7];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            //truy Cập trang web
            driver.Navigate().GoToUrl(url);
            try
            {
                driver.Navigate().GoToUrl("http://localhost:8838");
                IWebElement signUpLink = driver.FindElement(By.LinkText("Sign Up"));
                signUpLink.Click();
                string pageText = driver.PageSource;
                Assert.IsTrue(pageText.Contains("REGISTER"), "Không tìm thấy tiêu đề 'REGISTER'!");
                driver.FindElement(By.Name("FirstName")).SendKeys(firstName);
                driver.FindElement(By.Name("LastName")).SendKeys(lastName);
                driver.FindElement(By.Name("Address")).SendKeys(address);
                driver.FindElement(By.Name("Email")).SendKeys(email);
                driver.FindElement(By.Name("Phone")).SendKeys(phone);
                driver.FindElement(By.Name("Account")).SendKeys(account);
                driver.FindElement(By.Name("Password")).SendKeys(password);
                driver.FindElement(By.Name("ResetPassword")).SendKeys(confirmPassword);
                driver.FindElement(By.XPath("//input[@value='Nam']")).Click();
                driver.FindElement(By.Id("btnSubmit")).Click();
                IWebElement emailError = driver.FindElement(By.XPath("//li[contains(text(), 'Địa chỉ email không hợp lệ')]"));
                Assert.IsTrue(emailError.Displayed, "Lỗi email không hợp lệ không hiển thị!");
                WriteTestResultToExcel("Test_Register_InvalidEmail", "PASS", "Có Hiển Thị Thông Báo Lỗi");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Register_InvalidEmail", "FAIL", ex.Message);
                Assert.Fail("Fail: " + ex.Message);
            }

        }
        [Test]
        public void Test_Register_PassWordNotMatch()
        {
            string[] val = GetTestData("DangNhap_Testcase", "E31", "E39");
            string firstName = (string)val[0],
                lastName = (string)val[1],
                address = (string)val[2],
                email = (string)val[3],
                phone = (string)val[4],
                account = (string)val[5],
                password = (string)val[6],
                confirmPassword = (string)val[7];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            //truy Cập trang web
            driver.Navigate().GoToUrl(url);
            try
            {
                driver.Navigate().GoToUrl("http://localhost:8838");
                IWebElement signUpLink = driver.FindElement(By.LinkText("Sign Up"));
                signUpLink.Click();
                string pageText = driver.PageSource;
                Assert.IsTrue(pageText.Contains("REGISTER"), "Không tìm thấy tiêu đề 'REGISTER'!");
                driver.FindElement(By.Name("FirstName")).SendKeys(firstName);
                driver.FindElement(By.Name("LastName")).SendKeys(lastName);
                driver.FindElement(By.Name("Address")).SendKeys(address);
                driver.FindElement(By.Name("Email")).SendKeys(email);
                driver.FindElement(By.Name("Phone")).SendKeys(phone);
                driver.FindElement(By.Name("Account")).SendKeys(account);
                driver.FindElement(By.Name("Password")).SendKeys(password);
                driver.FindElement(By.Name("ResetPassword")).SendKeys(confirmPassword);
                driver.FindElement(By.XPath("//input[@value='Nam']")).Click();
                driver.FindElement(By.Id("btnSubmit")).Click();
                IWebElement passwordMismatchError = driver.FindElement(By.Id("LoiPassWord"));
                Assert.IsTrue(passwordMismatchError.Displayed, "Lỗi mật khẩu không khớp không hiển thị!");
                Assert.AreEqual("Mật khẩu không khớp nhau !", passwordMismatchError.Text, "Thông báo lỗi không đúng!");
                WriteTestResultToExcel("Test_Register_PassWordNotMatch", "Pass","Có Thông Báo Không Trùng Khớp Mật Khẩu");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Register_PassWordNotMatch", "FAIL", ex.Message);
                Assert.Fail("Fail: " + ex.Message);
            }
        }
        [Test]
        public void Test_Register_PassWordShort()
        {
            string[] val = GetTestData("DangNhap_Testcase", "E40", "E48");
            string firstName = (string)val[0],
                lastName = (string)val[1],
                address = (string)val[2],
                email = (string)val[3],
                phone = (string)val[4],
                account = (string)val[5],
                password = (string)val[6],
                confirmPassword = (string)val[7];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            //truy Cập trang web
            driver.Navigate().GoToUrl(url);
            try
            {
                driver.Navigate().GoToUrl("http://localhost:8838");
                IWebElement signUpLink = driver.FindElement(By.LinkText("Sign Up"));
                signUpLink.Click();
                string pageText = driver.PageSource;
                Assert.IsTrue(pageText.Contains("REGISTER"), "Không tìm thấy tiêu đề 'REGISTER'!");
                driver.FindElement(By.Name("FirstName")).SendKeys(firstName);
                driver.FindElement(By.Name("LastName")).SendKeys(lastName);
                driver.FindElement(By.Name("Address")).SendKeys(address);
                driver.FindElement(By.Name("Email")).SendKeys(email);
                driver.FindElement(By.Name("Phone")).SendKeys(phone);
                driver.FindElement(By.Name("Account")).SendKeys(account);
                driver.FindElement(By.Name("Password")).SendKeys(password);
                driver.FindElement(By.Name("ResetPassword")).SendKeys(confirmPassword);
                driver.FindElement(By.XPath("//input[@value='Nam']")).Click();
                driver.FindElement(By.Id("btnSubmit")).Click();
                Assert.IsTrue(pageText.Contains("Mật khẩu phải có ít nhất 6 ký tự"));
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Test_Register_PassWordShort", "FAIL", "Không tìm thấy thông báo lỗi mật khẩu quá ngắn!");
                Assert.Fail("Fail: " + ex.Message);
            }
        }

        /// <summary>
        /// Ghi kết quả kiểm thử vào file Excel
        /// </summary>
        /// <param name="testCaseName">Tên test case</param>
        /// <param name="result">PASS/FAIL</param>
        /// <param name="message">Chi tiết lỗi</param>
        public void WriteTestResultToExcel(string testCaseName, string result, string message)
        {
            FileInfo fileInfo = new FileInfo(resultFile);
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            using (var package = new ExcelPackage(fileInfo))
            {
                var worksheet = package.Workbook.Worksheets[0]; // Chọn sheet đầu tiên
                // Tìm hàng trống đầu tiên
                int rowIndex = 2; // Bỏ qua tiêu đề, bắt đầu từ hàng 2
                while (worksheet.Cells[rowIndex, 1].Value != null)
                {
                    rowIndex++;
                }
                // Ghi dữ liệu vào Excel
                worksheet.Cells[rowIndex, 1].Value = testCaseName; // Cột A: Name
                worksheet.Cells[rowIndex, 2].Value = result;       // Cột B: Result
                worksheet.Cells[rowIndex, 3].Value = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"); // Cột C: Time
                worksheet.Cells[rowIndex, 4].Value = message;      // Cột D: Detail

                package.Save();
            }
        }
        [TearDown]
        public void TearDown()
        {
            driver.Quit();
        }
    }
}
