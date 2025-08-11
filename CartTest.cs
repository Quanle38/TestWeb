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
using SeleniumExtras.WaitHelpers;

namespace TestWeb
{
    [TestFixture]
    class CartTest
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
                // 🔹 Chọn đúng sheet (đổi tên nếu cần)
                string sheetName = "Executed_Cart"; // Hoặc Executed_DangNhap nếu test đăng nhập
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
        public void Test_SuccessfulPurchase()
        {
            string[] val = GetTestData("QLGioHang_TestCase", "E4","E7");
            string prdname = (string)val[0],
                   adrr = (string)val[1],
                   phone = (string)val[2],
                   detail = (string)val[3];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                //Click sản phẩm
                IWebElement tissotContainer = driver.FindElement(By.XPath($"//div[@class='product-main simpleCart_shelfItem'][.//h3[contains(text(), '{prdname}')]]"));
                tissotContainer.Click();
                //Click add to cart
                // Tìm phần tử dựa trên đường dẫn href
                IWebElement addToCartButton = driver.FindElement(By.XPath("//a[contains(@href, '/Cart/AddProduct/25')]"));
                addToCartButton.Click();
                //Click buy
                IWebElement buyButton = driver.FindElement(By.XPath("//a[contains(@href, 'Cart/Checkout/')]"));
                buyButton.Click();
                //Nhập thông tin
                driver.FindElement(By.Id("DiaChiGiao")).SendKeys(adrr);
                driver.FindElement(By.Id("Sdt")).SendKeys(phone);
                driver.FindElement(By.Id("MoTa")).SendKeys(detail);
                //click go
                IWebElement goButton = driver.FindElement(By.XPath("//input[@type='submit' and @value='Go' and contains(@class, 'button')]"));
                goButton.Click();
                //hiển thị thành công
                WebDriverWait waits = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                IWebElement successMessage = wait.Until(ExpectedConditions.ElementIsVisible(By.XPath("//h5[contains(text(), 'Bạn đã mua hàng thành công!')]")));
                // Ghi kết quả PASS vào Excel
                WriteTestResultToExcel("Test_SuccessfulPurchase", "PASS", "Mua thành công");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_Search_NotExistProduct", "FAIL", ex.Message);
            }
        }
        [Test]
        public void Test_AddtoCart()
        {
            string[] val = GetTestData("QLGioHang_TestCase", "E8", "E8");
            string prdname = (string)val[0];               
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                //Click sản phẩm
                IWebElement tissotContainer = driver.FindElement(By.XPath($"//div[@class='product-main simpleCart_shelfItem'][.//h3[contains(text(), '{prdname}')]]"));
                tissotContainer.Click();
                //Click add to cart
                IWebElement addToCartButton = driver.FindElement(By.XPath("//a[contains(@href, '/Cart/AddProduct/25')]"));
                addToCartButton.Click();
                //Kiểm tra giỏ hàng có hiển thị
                IWebElement cartLink = wait.Until(SeleniumExtras.WaitHelpers.ExpectedConditions.ElementToBeClickable(By.CssSelector("a[href='/Cart']")));
                cartLink.Click();
                //Kiểm tra trang giỏ hàng hiển thị 
                IWebElement cartHeader = driver.FindElement(By.TagName("h2"));
                Assert.IsTrue(cartHeader.Text.Contains("CART"), "Tiêu đề không phải là 'CART'");
                //kiểm tra sản phẩm
                var items = driver.FindElements(By.CssSelector("div.item"));
                Assert.IsTrue(items.Count > 0, "Không có sản phẩm nào trong giỏ hàng.");
                // Ghi kết quả PASS vào Excel
                WriteTestResultToExcel("Test_AddtoCart", "PASS", "Thêm vào giỏ hàng thành công");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_AddtoCart", "FAIL","Không có sản phẩm");
            }
        }
        [Test]
        public void Test_Updateamount()
        {
            string[] val = GetTestData("QLGioHang_TestCase", "E9", "E10");
            string prdname = (string)val[0],
                   amount = (string)val[1];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                //Click sản phẩm
                IWebElement tissotContainer = driver.FindElement(By.XPath($"//div[@class='product-main simpleCart_shelfItem'][.//h3[contains(text(), '{prdname}')]]"));
                tissotContainer.Click();
                //Click add to cart
                IWebElement addToCartButton = driver.FindElement(By.XPath("//a[contains(@href, '/Cart/AddProduct/25')]"));
                addToCartButton.Click();
                //Kiểm tra giỏ hàng có hiển thị
                IWebElement cartLink = wait.Until(SeleniumExtras.WaitHelpers.ExpectedConditions.ElementToBeClickable(By.CssSelector("a[href='/Cart']")));
                cartLink.Click();
                //Kiểm tra trang giỏ hàng hiển thị 
                IWebElement cartHeader = driver.FindElement(By.TagName("h2"));
                Assert.IsTrue(cartHeader.Text.Contains("CART"), "Tiêu đề không phải là 'CART'");
                //kiểm tra sản phẩm
                var items = driver.FindElements(By.CssSelector("div.item"));
                Assert.IsTrue(items.Count > 0, "Không có sản phẩm nào trong giỏ hàng.");
                //Tăng số lượng
                IWebElement quantityInput = driver.FindElement(By.CssSelector("input.number[data-id='25']"));
                quantityInput.Clear();
                quantityInput.SendKeys(amount);
                //kiểm tra số lượng
                string updatedQuantity = quantityInput.GetAttribute("value");
                Assert.AreEqual(amount, updatedQuantity, "Số lượng không được cập nhật đúng.");
                // Ghi kết quả PASS vào Excel
                WriteTestResultToExcel("Test_UpdateAmount", "PASS", "Tăng số lượng thành công");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_UpdateAmount", "FAIL", "Không đúng");
            }
        }
        [Test]
        public void Test_DeleteInCart()
        {
            string[] val = GetTestData("QLGioHang_TestCase", "E8", "E8");
            string prdname = (string)val[0];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");

                // Click sản phẩm
                IWebElement tissotContainer = driver.FindElement(By.XPath($"//div[@class='product-main simpleCart_shelfItem'][.//h3[contains(text(), '{prdname}')]]"));
                tissotContainer.Click();

                // Click add to cart
                IWebElement addToCartButton = driver.FindElement(By.XPath("//a[contains(@href, '/Cart/AddProduct/25')]"));
                addToCartButton.Click();

                // Kiểm tra giỏ hàng có hiển thị
                IWebElement cartLink = wait.Until(SeleniumExtras.WaitHelpers.ExpectedConditions.ElementToBeClickable(By.CssSelector("a[href='/Cart']")));
                cartLink.Click();

                // Kiểm tra trang giỏ hàng hiển thị
                IWebElement cartHeader = driver.FindElement(By.TagName("h2"));
                Assert.IsTrue(cartHeader.Text.Contains("CART"), "Tiêu đề không phải là 'CART'");

                // Kiểm tra sản phẩm trong giỏ hàng
                var items = driver.FindElements(By.CssSelector("div.item"));
                Assert.IsTrue(items.Count > 0, "Không có sản phẩm");

                // Nhấn nút xóa
                IWebElement deleteButton = driver.FindElement(By.CssSelector("input.delete[value='X'][data-id='25']"));
                deleteButton.Click();

                // Chờ một chút để giỏ hàng cập nhật
                WebDriverWait waitForUpdate = new WebDriverWait(driver, TimeSpan.FromSeconds(5));
                waitForUpdate.Until(d => d.FindElements(By.CssSelector("div.item")).Count == 0);

                // Kiểm tra giỏ hàng có trống không
                var updatedItems = driver.FindElements(By.CssSelector("div.item"));
                Assert.IsTrue(updatedItems.Count == 0, "Giỏ hàng vẫn còn sản phẩm sau khi xóa");

                // Ghi kết quả PASS vào Excel
                WriteTestResultToExcel("Test_DeleteInCart", "PASS", "Xóa khỏi giỏ hàng thành công");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_DeleteInCart", "FAIL", "Lỗi: " + ex.Message);
            }
        }
        [Test]
        public void Test_UpdateAmount_NegativeQuantity()
        {
            string[] val = GetTestData("QLGioHang_TestCase", "E15", "E16");
            string prdname = (string)val[0];
            string amount = (string)val[1]; 
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");

                // Click sản phẩm
                IWebElement tissotContainer = driver.FindElement(By.XPath($"//div[@class='product-main simpleCart_shelfItem'][.//h3[contains(text(), '{prdname}')]]"));
                tissotContainer.Click();

                // Click add to cart
                IWebElement addToCartButton = driver.FindElement(By.XPath("//a[contains(@href, '/Cart/AddProduct/25')]"));
                addToCartButton.Click();

                // Kiểm tra giỏ hàng có hiển thị
                IWebElement cartLink = wait.Until(SeleniumExtras.WaitHelpers.ExpectedConditions.ElementToBeClickable(By.CssSelector("a[href='/Cart']")));
                cartLink.Click();

                // Kiểm tra trang giỏ hàng hiển thị
                IWebElement cartHeader = driver.FindElement(By.TagName("h2"));
                Assert.IsTrue(cartHeader.Text.Contains("CART"), "Tiêu đề không phải là 'CART'");

                // Kiểm tra sản phẩm trong giỏ hàng
                var items = driver.FindElements(By.CssSelector("div.item"));
                Assert.IsTrue(items.Count > 0, "Không có sản phẩm nào trong giỏ hàng.");
                // Tìm ô nhập số lượng và nhập số lượng âm
                IWebElement quantityInput = driver.FindElement(By.CssSelector("input.number[data-id='25']"));
                quantityInput.Clear();
                quantityInput.SendKeys(amount); // Sử dụng giá trị từ biến amount
                // Kiểm tra lại số lượng
                string updatedQuantity = quantityInput.GetAttribute("value");
                // Kiểm tra xem số lượng có phải là 0 hoặc vẫn là giá trị ban đầu
                Assert.IsTrue(updatedQuantity == "0" , "Số lượng không được cập nhật đúng khi nhập số lượng âm.");
                // Ghi kết quả PASS vào Excel
                WriteTestResultToExcel("Test_UpdateAmount_NegativeQuantity", "PASS", "Không thể nhập số lượng âm, xử lý đúng.");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_UpdateAmount_NegativeQuantity", "FAIL", "Lỗi: " );
            }
        }
        [Test]
        public void Test_PurchaseWithZeroQuantity()
        {
            string[] val = GetTestData("QLGioHang_TestCase", "E4", "E7");
            string prdname = (string)val[0],
                   adrr = (string)val[1],
                   phone = (string)val[2],
                   detail = (string)val[3];
            WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
            driver.Navigate().GoToUrl(url);
            try
            {
                // Kiểm tra trang chủ hiển thị
                Assert.IsTrue(driver.PageSource.Contains("Luxury Watches"), "Trang chủ không hiển thị!");
                // Click sản phẩm
                IWebElement tissotContainer = driver.FindElement(By.XPath($"//div[@class='product-main simpleCart_shelfItem'][.//h3[contains(text(), '{prdname}')]]"));
                tissotContainer.Click();
                // Click add to cart
                IWebElement addToCartButton = driver.FindElement(By.XPath("//a[contains(@href, '/Cart/AddProduct/25')]"));
                addToCartButton.Click();
                // Kiểm tra giỏ hàng có hiển thị và cập nhật số lượng về 0
                IWebElement cartLink = wait.Until(SeleniumExtras.WaitHelpers.ExpectedConditions.ElementToBeClickable(By.CssSelector("a[href='/Cart']")));
                cartLink.Click();
                // Kiểm tra trang giỏ hàng hiển thị 
                IWebElement cartHeader = driver.FindElement(By.TagName("h2"));
                Assert.IsTrue(cartHeader.Text.Contains("CART"), "Tiêu đề không phải là 'CART'");
                // Kiểm tra sản phẩm trong giỏ hàng
                var items = driver.FindElements(By.CssSelector("div.item"));
                Assert.IsTrue(items.Count > 0, "Không có sản phẩm nào trong giỏ hàng.");
                // Lấy ô nhập số lượng và thiết lập số lượng là 0
                IWebElement quantityInput = driver.FindElement(By.CssSelector("input.number[data-id='25']"));
                quantityInput.Clear();
                quantityInput.SendKeys("0");
                // Kiểm tra lại số lượng trong giỏ hàng sau khi nhập số lượng 0
                string updatedQuantity = quantityInput.GetAttribute("value");
                Assert.AreEqual("0", updatedQuantity, "Số lượng không phải là 0 khi đã nhập giá trị 0.");
                // Kiểm tra nút 'Buy' có bị vô hiệu hóa hoặc ẩn đi (nếu ứng dụng ngăn cấm mua khi số lượng là 0)
                IWebElement buyButton = driver.FindElement(By.XPath("//a[contains(@href, 'Cart/Checkout/')]"));
                bool isBuyButtonDisabled = buyButton.GetAttribute("class").Contains("disabled"); 
                Assert.IsTrue(isBuyButtonDisabled, "Nút mua hàng không bị vô hiệu hóa khi số lượng sản phẩm là 0.");
                // Ghi kết quả PASS vào Excel
                WriteTestResultToExcel("Test_PurchaseWithZeroQuantity", "PASS", "Mua hàng không thành công khi số lượng là 0");
            }
            catch (Exception ex)
            {
                // Ghi kết quả FAIL vào Excel nếu có lỗi
                WriteTestResultToExcel("Test_PurchaseWithZeroQuantity", "FAIL", "Lỗi: " + ex.Message);
            }
        }


    }
}
