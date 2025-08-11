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
    public class ProductTest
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
                string sheetName = "Executed_Product"; // Hoặc Executed_DangNhap nếu test đăng nhập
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
        public void Test_AddNewProduct()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                string[] val = GetTestData("QLSanPham_TestCase", "E4", "E15");
                string prdName = (string)val[0],
                    describe = (string)val[1],
                    amount = (string)val[2],
                    brand = (string)val[3],
                    category = (string)val[4],
                    price = (string)val[5],
                    img = (string)val[6],
                    img1 = (string)val[7],
                    img2 = (string)val[8],
                    img3 = (string)val[9],
                    rate = (string)val[10];
                //Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click product
                IWebElement productLink = driver.FindElement(By.XPath("//a[contains(@href, '/Admin/Product/Index')]"));
                productLink.Click();
                //Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click Thêm
                IWebElement addButton = driver.FindElement(By.XPath("//span[contains(text(), 'Thêm')]"));
                addButton.Click();
                //Nhập thông tin
                IWebElement inputField = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("TENSP")));
                inputField.SendKeys(prdName);
                IWebElement des = driver.FindElement(By.Id("MOTA"));
                des.SendKeys(describe);
                IWebElement amt = driver.FindElement(By.Id("SOLUONG"));
                amt.SendKeys(amount);
                IWebElement dropdownElement = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MATH")));
                SelectElement select = new SelectElement(dropdownElement);
                select.SelectByText(brand);
                IWebElement dropdown = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MALOAISP")));
                SelectElement selectCategory = new SelectElement(dropdown);
                selectCategory.SelectByText(category);
                IWebElement priceprd = driver.FindElement(By.Id("DONGIA"));
                priceprd.Clear();
                priceprd.SendKeys(price);
                IWebElement bigimg = driver.FindElement(By.Id("HINHLON"));
                bigimg.SendKeys(img);
                IWebElement imga = driver.FindElement(By.Id("HINHNHO1"));
                imga.SendKeys(img1);
                Console.WriteLine(""+ img1);
                IWebElement imgb = driver.FindElement(By.Id("HINHNHO2"));
                imgb.SendKeys(img2);
                IWebElement imgc = driver.FindElement(By.Id("HINHNHO3"));
                imgc.SendKeys(img3);
                IWebElement Rate = driver.FindElement(By.Id("DANHGIA"));
                Rate.SendKeys(rate);
                //Click  ok
                driver.FindElement(By.Id("btn-ok-create")).Click();
                IAlert alert = wait.Until(ExpectedConditions.AlertIsPresent());
                Console.WriteLine("Alert xuất hiện với nội dung: " + alert.Text);
                alert.Accept();
                // Kiểm tra thông báo thêm thành công
                IWebElement successMessage = wait.Until(ExpectedConditions.ElementIsVisible(By.XPath("//p[contains(text(), 'Thêm mới sản phẩm thành công')]")));
                Assert.IsTrue(successMessage.Displayed, "Thông báo thành công không hiển thị.");
                Assert.IsTrue(successMessage.Text.Contains("Thêm mới sản phẩm thành công"), "Nội dung thông báo không chính xác.");
                WriteTestResultToExcel("Test_AddNewProduct", "Pass", "Thêm mới sản phẩm thành công");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Test_AddNewProduct", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Test_AddNewProductNull()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                string[] val = GetTestData("QLSanPham_TestCase", "E4", "E15");
                string prdName = "",
                       describe = "",
                       amount = "",
                       brand = (string)val[3] ?? "DefaultBrand",
                       category = (string)val[4] ?? "DefaultCategory",
                       price = "",
                       img = "",
                       img1 = "",
                       img2 = "",
                       img3 = "",
                       rate = "";

                // Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");
                // Click product
                IWebElement productLink = driver.FindElement(By.XPath("//a[contains(@href, '/Admin/Product/Index')]"));
                productLink.Click();
                // Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Dashboard không hiển thị");
                // Click Thêm
                IWebElement addButton = driver.FindElement(By.XPath("//span[contains(text(), 'Thêm')]"));
                addButton.Click();
                // Nhập thông tin
                IWebElement prdname = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("TENSP")));
                if (!string.IsNullOrEmpty(prdName)) prdname.SendKeys(prdName);
                IWebElement des = driver.FindElement(By.Id("MOTA"));
                if (!string.IsNullOrEmpty(describe)) des.SendKeys(describe);
                IWebElement amt = driver.FindElement(By.Id("SOLUONG"));
                if (!string.IsNullOrEmpty(amount)) amt.SendKeys(amount);
                IWebElement dropdownElement = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MATH")));
                SelectElement select = new SelectElement(dropdownElement);
                select.SelectByText(brand);
                IWebElement dropdown = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MALOAISP")));
                SelectElement selectCategory = new SelectElement(dropdown);
                selectCategory.SelectByText(category);
                IWebElement priceprd = driver.FindElement(By.Id("DONGIA"));
                if (!string.IsNullOrEmpty(price)) priceprd.SendKeys(price);
                IWebElement bigimg = driver.FindElement(By.Id("HINHLON"));
                if (!string.IsNullOrEmpty(img)) bigimg.SendKeys(img);
                IWebElement imga = driver.FindElement(By.Id("HINHNHO1"));
                if (!string.IsNullOrEmpty(img1)) imga.SendKeys(img1);
                IWebElement imgb = driver.FindElement(By.Id("HINHNHO2"));
                if (!string.IsNullOrEmpty(img2)) imgb.SendKeys(img2);
                IWebElement imgc = driver.FindElement(By.Id("HINHNHO3"));
                if (!string.IsNullOrEmpty(img3)) imgc.SendKeys(img3);
                IWebElement Rate = driver.FindElement(By.Id("DANHGIA"));
                if (!string.IsNullOrEmpty(rate)) Rate.SendKeys(rate);
                // Click OK
                driver.FindElement(By.Id("btn-ok-create")).Click();
                // Kiểm tra thông báo yêu cầu nhập
                Assert.IsTrue(prdname.GetAttribute("validationMessage").Contains("Please fill out this field"), "Trường Tên sản không hiển thị lỗi!");
                WriteTestResultToExcel("Login_AddBrandNull", "Pass", "Có hiển thị thông báo yêu cầu nhập");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Login_AddBrandNull", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Test_AddNewProductInvalidAmount()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                string[] val = GetTestData("QLSanPham_TestCase", "E16", "E26");
                string prdName = (string)val[0],
                    describe = (string)val[1],
                    amount = (string)val[2],
                    brand = (string)val[3],
                    category = (string)val[4],
                    price = (string)val[5],
                    img = (string)val[6],
                    img1 = (string)val[7],
                    img2 = (string)val[8],
                    img3 = (string)val[9],
                    rate = (string)val[10];
                //Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click product
                IWebElement productLink = driver.FindElement(By.XPath("//a[contains(@href, '/Admin/Product/Index')]"));
                productLink.Click();
                //Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click Thêm
                IWebElement addButton = driver.FindElement(By.XPath("//span[contains(text(), 'Thêm')]"));
                addButton.Click();
                //Nhập thông tin
                IWebElement inputField = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("TENSP")));
                inputField.SendKeys(prdName);
                IWebElement des = driver.FindElement(By.Id("MOTA"));
                des.SendKeys(describe);
                IWebElement amt = driver.FindElement(By.Id("SOLUONG"));
                amt.SendKeys(amount);
                IWebElement dropdownElement = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MATH")));
                SelectElement select = new SelectElement(dropdownElement);
                select.SelectByText(brand);
                IWebElement dropdown = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MALOAISP")));
                SelectElement selectCategory = new SelectElement(dropdown);
                selectCategory.SelectByText(category);
                IWebElement priceprd = driver.FindElement(By.Id("DONGIA"));
                priceprd.Clear();
                priceprd.SendKeys(price);
                IWebElement bigimg = driver.FindElement(By.Id("HINHLON"));
                bigimg.SendKeys(img);
                IWebElement imga = driver.FindElement(By.Id("HINHNHO1"));
                imga.SendKeys(img1);
                Console.WriteLine("" + img1);
                IWebElement imgb = driver.FindElement(By.Id("HINHNHO2"));
                imgb.SendKeys(img2);
                IWebElement imgc = driver.FindElement(By.Id("HINHNHO3"));
                imgc.SendKeys(img3);
                IWebElement Rate = driver.FindElement(By.Id("DANHGIA"));
                Rate.SendKeys(rate);
                Console.WriteLine(img1 + img2 + img3 + img);
                //Click  ok
                driver.FindElement(By.Id("btn-ok-create")).Click();
                // Kiểm tra thông báo số lượng không thể âm
                Assert.IsTrue(amt.GetAttribute("validationMessage").Contains("Value must be greater than or equal to 1."), "Không thông báo lỗi số lượng!");
                WriteTestResultToExcel("Test_AddNewProductInvalidAmount", "Pass", "Hiển thị ràng buộc số lượng");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Test_AddNewProductInvalidAmount", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Test_AddNewProductInvalidPrice()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                string[] val = GetTestData("QLSanPham_TestCase", "E27", "E37");
                string prdName = (string)val[0],
                    describe = (string)val[1],
                    amount = (string)val[2],
                    brand = (string)val[3],
                    category = (string)val[4],
                    price = (string)val[5],
                    img = (string)val[6],
                    img1 = (string)val[7],
                    img2 = (string)val[8],
                    img3 = (string)val[9],
                    rate = (string)val[10];
                //Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click product
                IWebElement productLink = driver.FindElement(By.XPath("//a[contains(@href, '/Admin/Product/Index')]"));
                productLink.Click();
                //Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click Thêm
                IWebElement addButton = driver.FindElement(By.XPath("//span[contains(text(), 'Thêm')]"));
                addButton.Click();
                //Nhập thông tin
                IWebElement inputField = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("TENSP")));
                inputField.SendKeys(prdName);
                IWebElement des = driver.FindElement(By.Id("MOTA"));
                des.SendKeys(describe);
                IWebElement amt = driver.FindElement(By.Id("SOLUONG"));
                amt.SendKeys(amount);
                IWebElement dropdownElement = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MATH")));
                SelectElement select = new SelectElement(dropdownElement);
                select.SelectByText(brand);
                IWebElement dropdown = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MALOAISP")));
                SelectElement selectCategory = new SelectElement(dropdown);
                selectCategory.SelectByText(category);
                IWebElement priceprd = driver.FindElement(By.Id("DONGIA"));
                priceprd.Clear();
                priceprd.SendKeys(price);
                IWebElement bigimg = driver.FindElement(By.Id("HINHLON"));
                bigimg.SendKeys(img);
                IWebElement imga = driver.FindElement(By.Id("HINHNHO1"));
                imga.SendKeys(img1);
                Console.WriteLine("" + img1);
                IWebElement imgb = driver.FindElement(By.Id("HINHNHO2"));
                imgb.SendKeys(img2);
                IWebElement imgc = driver.FindElement(By.Id("HINHNHO3"));
                imgc.SendKeys(img3);
                IWebElement Rate = driver.FindElement(By.Id("DANHGIA"));
                Rate.SendKeys(rate);
                Console.WriteLine(img1 + img2 + img3 + img);
                //Click  ok
                driver.FindElement(By.Id("btn-ok-create")).Click();
                // Kiểm tra thông báo số lượng không thể âm
                Assert.IsTrue(priceprd.GetAttribute("validationMessage").Contains("Value must be greater than or equal to 100000."), "Không thông báo lỗi giá!");
                WriteTestResultToExcel("Test_AddNewProductInvalidPrice", "Pass", "Hiển thị ràng buộc giá");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Test_AddNewProductInvalidPrice", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Test_AddNewProductNullDescription()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                string[] val = GetTestData("QLSanPham_TestCase", "E4", "E14");
                string prdName = (string)val[0],
                    describe = "",
                    amount = (string)val[2],
                    brand = (string)val[3],
                    category = (string)val[4],
                    price = (string)val[5],
                    img = (string)val[6],
                    img1 = (string)val[7],
                    img2 = (string)val[8],
                    img3 = (string)val[9],
                    rate = (string)val[10];
                //Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click product
                IWebElement productLink = driver.FindElement(By.XPath("//a[contains(@href, '/Admin/Product/Index')]"));
                productLink.Click();
                //Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click Thêm
                IWebElement addButton = driver.FindElement(By.XPath("//span[contains(text(), 'Thêm')]"));
                addButton.Click();
                //Nhập thông tin
                IWebElement inputField = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("TENSP")));
                inputField.SendKeys(prdName);
                IWebElement des = driver.FindElement(By.Id("MOTA"));
                des.SendKeys(describe);
                IWebElement amt = driver.FindElement(By.Id("SOLUONG"));
                amt.SendKeys(amount);
                IWebElement dropdownElement = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MATH")));
                SelectElement select = new SelectElement(dropdownElement);
                select.SelectByText(brand);
                IWebElement dropdown = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MALOAISP")));
                SelectElement selectCategory = new SelectElement(dropdown);
                selectCategory.SelectByText(category);
                IWebElement priceprd = driver.FindElement(By.Id("DONGIA"));
                priceprd.Clear();
                priceprd.SendKeys(price);
                IWebElement bigimg = driver.FindElement(By.Id("HINHLON"));
                bigimg.SendKeys(img);
                IWebElement imga = driver.FindElement(By.Id("HINHNHO1"));
                imga.SendKeys(img1);
                Console.WriteLine("" + img1);
                IWebElement imgb = driver.FindElement(By.Id("HINHNHO2"));
                imgb.SendKeys(img2);
                IWebElement imgc = driver.FindElement(By.Id("HINHNHO3"));
                imgc.SendKeys(img3);
                IWebElement Rate = driver.FindElement(By.Id("DANHGIA"));
                Rate.SendKeys(rate);
                //Click  ok
                driver.FindElement(By.Id("btn-ok-create")).Click();              
                // Kiểm tra thông báo ràng buộc mô tả
                Assert.IsTrue(des.GetAttribute("validationMessage").Contains("Please fill out this field."), "Không thông báo ràng buộc cho đánh giá!");
                WriteTestResultToExcel("Test_AddNewProductNullDescription", "Pass", "Có hiển thị yêu cầu nhập Mô tả");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Test_AddNewProductNullDescription", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Test_AddNewProductNullRegard()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                string[] val = GetTestData("QLSanPham_TestCase", "E55", "E65");
                string prdName = (string)val[0],
                    describe = (string)val[1],
                    amount = (string)val[2],
                    brand = (string)val[3],
                    category = (string)val[4],
                    price = (string)val[5],
                    img = (string)val[6],
                    img1 = (string)val[7],
                    img2 = (string)val[8],
                    img3 = (string)val[9],
                    rate = "";
                //Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click product
                IWebElement productLink = driver.FindElement(By.XPath("//a[contains(@href, '/Admin/Product/Index')]"));
                productLink.Click();
                //Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Dashboard không hiển thị");
                //Click Thêm
                IWebElement addButton = driver.FindElement(By.XPath("//span[contains(text(), 'Thêm')]"));
                addButton.Click();
                //Nhập thông tin
                IWebElement inputField = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("TENSP")));
                inputField.SendKeys(prdName);
                IWebElement des = driver.FindElement(By.Id("MOTA"));
                des.SendKeys(describe);
                IWebElement amt = driver.FindElement(By.Id("SOLUONG"));
                amt.SendKeys(amount);
                IWebElement dropdownElement = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MATH")));
                SelectElement select = new SelectElement(dropdownElement);
                select.SelectByText(brand);
                IWebElement dropdown = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MALOAISP")));
                SelectElement selectCategory = new SelectElement(dropdown);
                selectCategory.SelectByText(category);
                IWebElement priceprd = driver.FindElement(By.Id("DONGIA"));
                priceprd.Clear();
                priceprd.SendKeys(price);
                IWebElement bigimg = driver.FindElement(By.Id("HINHLON"));
                bigimg.SendKeys(img);
                IWebElement imga = driver.FindElement(By.Id("HINHNHO1"));
                imga.SendKeys(img1);
                Console.WriteLine("" + img1);
                IWebElement imgb = driver.FindElement(By.Id("HINHNHO2"));
                imgb.SendKeys(img2);
                IWebElement imgc = driver.FindElement(By.Id("HINHNHO3"));
                imgc.SendKeys(img3);
                IWebElement Rate = driver.FindElement(By.Id("DANHGIA"));
                Rate.SendKeys(rate);
                //Click  ok
                driver.FindElement(By.Id("btn-ok-create")).Click();
                // Kiểm tra thông báo ràng buộc mô tả
                Assert.IsTrue(Rate.GetAttribute("validationMessage").Contains("Please fill out this field."), "Không thông báo ràng buộc cho đánh giá!");
                WriteTestResultToExcel("Test_AddNewProductNullRegard", "Pass", "Có hiển thị yêu cầu nhập Đánh Giá");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Test_AddNewProductNullDescription", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Test_AddNewProductNullImage()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                string[] val = GetTestData("QLSanPham_TestCase", "E4", "E14");
                string prdName = (string)val[0],
                    describe = (string)val[1],
                    amount = (string)val[2],
                    brand = (string)val[3],
                    category = (string)val[4],
                    price = (string)val[5],
                    img = "",
                    img1 = "",
                    img2 = "",
                    img3 = "",
                    rate = (string)val[10];

                // Xác nhận trang hiển thị tiêu đề Dashboard
                IWebElement header = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(header.Displayed, "Tiêu đề Dashboard không hiển thị");

                // Click vào liên kết Product
                IWebElement productLink = driver.FindElement(By.XPath("//a[contains(@href, '/Admin/Product/Index')]"));
                productLink.Click();

                // Kiểm tra trang quản lý hiển thị
                IWebElement title = driver.FindElement(By.ClassName("page-header"));
                Assert.IsTrue(title.Displayed, "Tiêu đề Quản lý Sản phẩm không hiển thị");

                // Click nút Thêm
                IWebElement addButton = driver.FindElement(By.XPath("//span[contains(text(), 'Thêm')]"));
                addButton.Click();

                // Nhập thông tin sản phẩm
                IWebElement inputField = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("TENSP")));
                inputField.SendKeys(prdName);
                IWebElement des = driver.FindElement(By.Id("MOTA"));
                des.SendKeys(describe);
                IWebElement amt = driver.FindElement(By.Id("SOLUONG"));
                amt.SendKeys(amount);
                IWebElement dropdownElement = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MATH")));
                SelectElement select = new SelectElement(dropdownElement);
                select.SelectByText(brand);
                IWebElement dropdown = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("MALOAISP")));
                SelectElement selectCategory = new SelectElement(dropdown);
                selectCategory.SelectByText(category);
                IWebElement priceprd = driver.FindElement(By.Id("DONGIA"));
                priceprd.Clear();
                priceprd.SendKeys(price); 
                //Bỏ qua chọn hình
                // Click nút OK
                IWebElement submitButton = driver.FindElement(By.Id("btn-ok-create"));
                submitButton.Click();
                // Kiểm tra thông báo ràng buộc cho trường HINHLON
                IWebElement errorMessage = driver.FindElement(By.XPath("//span[@id='HINHLON-error']"));
                Assert.IsTrue(errorMessage.Displayed, "Không có thông báo ràng buộc khi không chọn file ảnh!");
                WriteTestResultToExcel("Test_AddNewProductNullImage", "Pass", "Bắt buộc chọn file hoạt động chính xác");
            }
            catch (Exception ex)
            {
                WriteTestResultToExcel("Test_AddNewProductNullImage", "FAIL", ex.Message);
            }
        }

    }
}