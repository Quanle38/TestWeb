using NUnit.Framework;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using System;
using System.IO;
using OfficeOpenXml;
using System.Threading;
using OpenQA.Selenium.Support.UI;
using System.Linq;
using SeleniumExtras.WaitHelpers;

namespace TestWeb
{
    [TestFixture]
    public class BrandTest
    {
        private IWebDriver driver;
        private string url = "http://localhost:8838/Admin/Login/Login"; // Cập nhật URL của bạn
        private static string testDataFile = @"D:\Nam3\BDCLPM\ĐBCLPM.xlsx"; // File test case
        private static string resultFile = @"D:\Nam3\BDCLPM\Executed.xlsx";   // File lưu kết quả
        [SetUp]
        public void SetUp()
        {
            driver = new ChromeDriver();
            driver.Manage().Window.Maximize();
            driver.Navigate().GoToUrl(url);
            driver.FindElement(By.Name("UserName")).SendKeys("admin");
            driver.FindElement(By.Name("Password")).SendKeys("123456");
            driver.FindElement(By.XPath("//input[@type='submit']")).Click();
        }
        [TearDown]
        public void TearDown()
        {
            Thread.Sleep(1000);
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
                // Chọn đúng sheet (đổi tên nếu cần)
                string sheetName = "Executed_Brand"; // Hoặc Executed_DangNhap nếu test đăng nhập
                ExcelWorksheet worksheet = package.Workbook.Worksheets[sheetName]
                ?? package.Workbook.Worksheets.Add(sheetName);

                // Tìm hàng trống đầu tiên (bắt đầu từ dòng thứ 2)
                int rowIndex = 2;
                while (!string.IsNullOrEmpty(worksheet.Cells[rowIndex, 1].Text))
                {
                    rowIndex++;
                }

                // Ghi dữ liệu vào Excel
                worksheet.Cells[rowIndex, 1].Value = testCaseName;
                worksheet.Cells[rowIndex, 2].Value = result;
                worksheet.Cells[rowIndex, 3].Value = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                worksheet.Cells[rowIndex, 4].Value = message;

                // Lưu file
                package.Save();
            }
        }

        [Test]
        public void Test_AddBrand()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                string[] val = GetTestData("QLThuongHieu_TestCase", "E4", "E5");
                string BrandName = (string)val[0],
                    fileaddress = (string)val[1].Trim();
                //Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click Category
                IWebElement categoryMenu = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[contains(text(), 'Category')]")));
                categoryMenu.Click();
                //Click productbrand
                IWebElement productBrandMenu = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[contains(text(), 'Product Brands')]")));
                productBrandMenu.Click();
                //Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click Thêm
                IWebElement addButton = driver.FindElement(By.XPath("//span[contains(text(), 'Thêm')]"));
                addButton.Click();
                //Nhập thông tin
                driver.FindElement(By.Id("TENTH")).SendKeys(BrandName);
                IWebElement fileInput = driver.FindElement(By.Id("HINHTH"));
                fileInput.SendKeys(fileaddress);
                //Click  ok
                driver.FindElement(By.Id("btn-ok-create")).Click();
                try
                {
                    wait.Until(ExpectedConditions.AlertIsPresent());
                    IAlert alert = driver.SwitchTo().Alert();
                    Console.WriteLine("Alert xuất hiện: " + alert.Text);
                    alert.Accept();
                }
                catch (WebDriverTimeoutException)
                {
                    Console.WriteLine("Không có alert nào xuất hiện.");
                }
                IWebElement successMessage = wait.Until(ExpectedConditions.ElementIsVisible(By.XPath("//p[@style='color:green; margin-bottom: 10px;margin-top:40px']")));
                Assert.IsTrue(successMessage.Text.Contains("Thêm mới thương hiệu thành công"), "Thêm thương hiệu thất bại!");
                WriteTestResultToExcel("Login_AddBrand", "Pass", "Thêm mới thương hiệu thành công");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Login_AddBrand", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Test_AddBrandNull()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(20));
                string[] val = GetTestData("QLThuongHieu_TestCase", "E4", "E5");
                string BrandName = (string)val[0],
                    fileaddress = (string)val[1].Trim();
                BrandName = "";
                fileaddress = "";
                //Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click Category
                IWebElement categoryMenu = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[contains(text(), 'Category')]")));
                categoryMenu.Click();
                //Click productbrand
                IWebElement productBrandMenu = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[contains(text(), 'Product Brands')]")));
                productBrandMenu.Click();
                //Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click Thêm
                IWebElement addButton = driver.FindElement(By.XPath("//span[contains(text(), 'Thêm')]"));
                addButton.Click();
                //Nhập thông tin
                IWebElement tenth = driver.FindElement(By.Id("TENTH"));
                tenth.SendKeys(BrandName);
                IWebElement hinhth = driver.FindElement(By.Id("TENHINHTH"));
                hinhth.SendKeys(fileaddress);
                //Click  ok
                driver.FindElement(By.Id("btn-ok-create")).Click();
                Thread.Sleep(1000);
                string tenThuongHieuValidation = tenth.GetAttribute("validationMessage");
                Console.WriteLine($"Tên thương hiệu: {tenThuongHieuValidation}");
                //Kiểm tra yêu cầu nhập
                IWebElement namebrand = driver.FindElement(By.Id("TENTH"));
                Assert.IsTrue(namebrand.GetAttribute("validationMessage").Contains("Please fill out this field"), "Trường PassWord không hiển thị lỗi!");
                WriteTestResultToExcel("Login_AddBrandNull", "Pass", "Có hiển thị thông báo yêu cầu nhập");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Login_AddBrandNull", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Test_AddBrandNullName()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(20));
                string[] val = GetTestData("QLThuongHieu_TestCase", "E4", "E5");
                string BrandName = (string)val[0],
                    fileaddress = (string)val[1].Trim();
                BrandName = "";
                //Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click Category
                IWebElement categoryMenu = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[contains(text(), 'Category')]")));
                categoryMenu.Click();
                //Click productbrand
                IWebElement productBrandMenu = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[contains(text(), 'Product Brands')]")));
                productBrandMenu.Click();
                //Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click Thêm
                IWebElement addButton = driver.FindElement(By.XPath("//span[contains(text(), 'Thêm')]"));
                addButton.Click();
                //Nhập thông tin
                IWebElement tenth = driver.FindElement(By.Id("TENTH"));
                IWebElement hinhth = driver.FindElement(By.Id("TENHINHTH"));
                hinhth.SendKeys(fileaddress);
                //Click  ok
                driver.FindElement(By.Id("btn-ok-create")).Click();
                IWebElement namebrand = driver.FindElement(By.Id("TENTH"));
                Assert.IsTrue(namebrand.GetAttribute("validationMessage").Contains("Please fill out this field"), "Trường Name không hiển thị lỗi!");
                WriteTestResultToExcel("Test_AddBrandNullName", "PASS", "Có yêu cầu nhập Mật Khẩu");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Login_AddBrandNullName", "FAIL", ex.Message);
            }
        }
  
        [Test]
        public void Test_AddBrandNullImage()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(20));
                string[] val = GetTestData("QLThuongHieu_TestCase", "E4", "E5");
                string BrandName = (string)val[0];

                // Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");
                // Click Category
                IWebElement categoryMenu = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[contains(text(), 'Category')]")));
                categoryMenu.Click();
                // Click productbrand
                IWebElement productBrandMenu = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[contains(text(), 'Product Brands')]")));
                productBrandMenu.Click();
                // Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Dashboard không hiển thị");
                // Click Thêm
                IWebElement addButton = driver.FindElement(By.XPath("//span[contains(text(), 'Thêm')]"));
                addButton.Click();
                // Nhập thông tin
                IWebElement tenth = driver.FindElement(By.Id("TENTH"));
                tenth.SendKeys(BrandName);
                // Không gửi file
                IWebElement hinhth = driver.FindElement(By.Id("HINHTH"));
                // Click OK
                driver.FindElement(By.Id("btn-ok-create")).Click();
                // Lấy validationMessage qua JavaScript
                IJavaScriptExecutor js = (IJavaScriptExecutor)driver;
                string validationMessage = (string)js.ExecuteScript("return arguments[0].validationMessage;", hinhth);
                // Kiểm tra thông báo lỗi
                Assert.IsTrue(validationMessage.Contains("Please select a file"),$"Trường Image không hiển thị lỗi! Thông báo nhận được: '{validationMessage}'");
                // Ghi kết quả
                WriteTestResultToExcel("Test_AddBrandNullImage", "PASS", "Có yêu cầu chọn File ảnh");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Login_AddBrandNullImage", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Test_AddBrandInvalidFileType()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                string[] val = GetTestData("QLThuongHieu_TestCase", "E11", "E12");
                string BrandName = (string)val[0],
                       fileaddress = (string)val[1].Trim();

                // Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");

                // Click vào Category
                IWebElement categoryMenu = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[contains(text(), 'Category')]")));
                categoryMenu.Click();

                // Click vào Product Brands
                IWebElement productBrandMenu = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[contains(text(), 'Product Brands')]")));
                productBrandMenu.Click();

                // Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Dashboard không hiển thị");

                // Click Thêm
                IWebElement addButton = driver.FindElement(By.XPath("//span[contains(text(), 'Thêm')]"));
                addButton.Click();

                // Nhập thông tin thương hiệu
                driver.FindElement(By.Id("TENTH")).SendKeys(BrandName);

                // Nhập file không hợp lệ
                IWebElement fileInput = driver.FindElement(By.Id("HINHTH"));
                fileInput.SendKeys(fileaddress);

                // Click nút "OK"
                driver.FindElement(By.Id("btn-ok-create")).Click();

                // Kiểm tra xem có xuất hiện alert thành công hay không
                try
                {
                    WebDriverWait waitAlert = new WebDriverWait(driver, TimeSpan.FromSeconds(5));
                    IAlert alert = waitAlert.Until(ExpectedConditions.AlertIsPresent());

                    // Nếu alert xuất hiện, kiểm tra nội dung
                    string alertText = alert.Text;
                    Assert.IsTrue(alertText.Contains("upload image success"), "Thông báo không đúng nội dung.");

                    // Alert xuất hiện -> Fail
                    alert.Accept();
                    WriteTestResultToExcel("Login_AddBrandInvalidFileType", "FAIL", "Tệp không hợp lệ nhưng vẫn được thêm thành công");
                }
                catch (WebDriverTimeoutException)
                {
                    // Nếu không có alert xuất hiện, kiểm tra thông báo lỗi trên giao diện
                    IWebElement errorMessage = wait.Until(ExpectedConditions.ElementIsVisible(By.ClassName("error-message")));
                    Assert.IsTrue(errorMessage.Displayed, "Thông báo lỗi không hiển thị.");
                    Assert.IsTrue(errorMessage.Text.Contains("loại file không phù hợp"), "Thông báo lỗi không đúng nội dung.");
                    // Không có alert -> Pass
                    WriteTestResultToExcel("Login_AddBrandInvalidFileType", "Pass", "Tệp không hợp lệ thêm không thành công");
                }
            }
            catch (Exception ex)
            {
                // Ghi kết quả Fail vào Excel nếu có lỗi xảy ra
                WriteTestResultToExcel("Login_AddBrandInvalidFileType", "FAIL", ex.Message);
            }
        }

        [Test]
        public void Test_DeleteBrand()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                string[] val = GetTestData("QLThuongHieu_TestCase", "E34", "E34");
                string BrandName = (string)val[0];

                // Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");
                Console.WriteLine("BrandName: " + BrandName);

                // Click vào Category
                IWebElement categoryMenu = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[contains(text(), 'Category')]")));
                categoryMenu.Click();

                // Click vào Product Brands
                IWebElement productBrandMenu = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[contains(text(), 'Product Brands')]")));
                productBrandMenu.Click();

                // Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Dashboard không hiển thị");

                // Tìm thương hiệu cần xóa
                IWebElement row = driver.FindElement(By.XPath($"//tr[td[text()='{BrandName}']]"));

                // Nhấn nút xóa
                IWebElement deleteButton = row.FindElement(By.CssSelector("button.btn-danger"));
                deleteButton.Click();

                // Xác nhận popup xóa hiển thị
                IWebElement deletePopup = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("myDeletePopup")));
                Assert.IsTrue(deletePopup.Displayed, "Popup delete không hiển thị");

                // Nhấn nút OK trên popup
                IWebElement okButton = wait.Until(ExpectedConditions.ElementToBeClickable(By.Id("btn-ok-delete")));
                okButton.Click();

                // Xử lý reload hoặc kiểm tra thông báo
                wait.Until(ExpectedConditions.AlertIsPresent());
                IAlert alert = driver.SwitchTo().Alert();
                alert.Accept();

                WriteTestResultToExcel("Login_DeleteBrand", "Pass", "Xóa thương hiệu thành công");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Login_DeleteBrand", "FAIL", ex.Message);
            }
        }


    }
}
