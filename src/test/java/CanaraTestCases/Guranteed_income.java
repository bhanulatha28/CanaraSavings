package CanaraTestCases;

import java.time.Duration;
import org.openqa.selenium.*;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.interactions.Actions;
import org.openqa.selenium.support.ui.*;
import org.testng.annotations.*;
import io.github.bonigarcia.wdm.WebDriverManager;
import utilities.ExcelUtils;

public class Guranteed_income {

    WebDriver driver;
    WebDriverWait wait;
    String excelPath;

    // ---------- Locators ----------
    By mobileField = By.cssSelector("#outlined-basic");
    By proceedBtn = By.xpath("//*[@id=\"root\"]/div/div/div/div/div[1]/div[2]/div[2]/div/button/div");
    By otpField = By.cssSelector("#outlined-basic");
    By verifyDetailsBtn = By.xpath("//*[@id=\"root\"]/div/div/div/div/div[1]/div[2]/div[2]/div[2]/div[2]/button/div[2]");
    By savingsPlanBtn = By.xpath("//div[contains(text(),'Savings Plan')]");
    By firstName = By.cssSelector("input[id=':r4:']");
    By middleName = By.cssSelector("input[id=':r5:']");
    By lastName = By.cssSelector("input[id=':r6:']");
    By dob = By.xpath("//*[@id=\":r7:\"]");
    By annualIncome = By.cssSelector("input[id=':r9:']");
    By email = By.cssSelector("input[id=':rc:']");
    By maritalStatusDropdown = By.xpath("//label[contains(text(),'Marital Status')]/following::div[1]");
    By occupationDropdown = By.xpath("//label[contains(text(),'Occupation')]/following::div[1]");
    By lifeStageDropdown = By.xpath("//label[contains(text(),'Life Stage')]/following::div[1]");
    By investmentGoalDropdown = By.xpath("//label[contains(text(),'Investment Goal')]/following::div[1]");
    By riskAppetiteDropdown = By.xpath("//label[contains(text(),'Risk Appetite')]/following::div[1]");
    By genderRadio = By.cssSelector("input[value='G002']");
    By proceedBtnAfterForm = By.xpath("//*[@id=\"root\"]/div/div/div/div/div/div/div[2]/div[3]/div/button/div");
    By hideVariantsBtn = By.xpath("//div[contains(text(),'Hide variants')]");
    By viewDetailsBtn = By.xpath("//button[contains(text(),'View Details')]");
    By investment_Amount= By.xpath("/html/body/div/div/div/div/div/div[1]/div/div/div[2]/div[2]/div/div[1]/div/div/input");
    By investment_Frequency= By.xpath("/html/body/div/div/div/div/div/div[1]/div/div/div[2]/div[2]/div/div[2]/div/div/div");
    By investement_Term= By.xpath("/html/body/div/div/div/div/div/div[1]/div/div/div[2]/div[2]/div/div[3]/div/div/div");
    By policy_Term= By.xpath("/html/body/div/div/div/div/div/div[1]/div/div/div[2]/div[2]/div/div[4]/div/div/div");
    By benefit_Option=By.xpath("/html/body/div/div/div/div/div/div[1]/div/div/div[2]/div[2]/div/div[5]/div/div/div");
    By generate_btn_in_quotePage=By.xpath("//*[@id=\"root\"]/div/div/div/div/div[1]/div/div/div[2]/div[2]/div/div[6]/div/button/div");
    
   
    

    @BeforeClass
    public void setup() {
        WebDriverManager.chromedriver().setup();
        driver = new ChromeDriver();
        driver.manage().window().maximize();
        wait = new WebDriverWait(driver, Duration.ofSeconds(15));

        excelPath = System.getProperty("user.dir") + "/Canaratestdata/canara_logindata.xlsx";
        ExcelUtils.setExcelFile(excelPath, "Sheet1");
    }

    @Test
    public void premiumCalculationTest() throws Exception {
        int rowCount = ExcelUtils.getRowCount();

        for (int i = 1; i <= rowCount; i++) {

            // Read data from Excel
            String mobile = ExcelUtils.getCellData(i, 0);
            String otp = ExcelUtils.getCellData(i, 1);
            String fname = ExcelUtils.getCellData(i, 2);
            String mname = ExcelUtils.getCellData(i, 3);
            String lname = ExcelUtils.getCellData(i, 4);
            String dobValue = ExcelUtils.getCellData(i, 5);
            String annualInc = ExcelUtils.getCellData(i, 6);
            String emailVal = ExcelUtils.getCellData(i, 7);
            String maritalStatus = ExcelUtils.getCellData(i, 8);
            String occupation = ExcelUtils.getCellData(i, 9);
            String lifeStage = ExcelUtils.getCellData(i, 10);
            String investGoal = ExcelUtils.getCellData(i, 11);
            String riskAppetite = ExcelUtils.getCellData(i, 12);
            String gender = ExcelUtils.getCellData(i, 13);
            String isForYourself = ExcelUtils.getCellData(i, 14);
            String Investment_amount = ExcelUtils.getCellData(i, 15);
            String investement_frequency= ExcelUtils.getCellData(i, 16);
            String investement_term= ExcelUtils.getCellData(i, 17);
            String policy_term= ExcelUtils.getCellData(i, 18);
            String beneft_option= ExcelUtils.getCellData(i, 19);
            


            // Step 1: Open website
            driver.get("https://banca.upsure.io/");
            Thread.sleep(3000);

            // Step 2: Enter mobile and proceed
            driver.findElement(mobileField).sendKeys(mobile);
            driver.findElement(proceedBtn).click();
            Thread.sleep(2000);

            // Step 3: Enter OTP
            driver.findElement(otpField).sendKeys(otp);
            driver.findElement(verifyDetailsBtn).click();
            Thread.sleep(3000);

            // Step 4: Click Savings Plan
            wait.until(ExpectedConditions.elementToBeClickable(savingsPlanBtn)).click();
            Thread.sleep(2000);

            // Step 5: Fill user details
            driver.findElement(firstName).sendKeys(fname);
            driver.findElement(middleName).sendKeys(mname);
            driver.findElement(lastName).sendKeys(lname);
            WebElement dobField=driver.findElement(dob);
            dobField.click();
            dobField.sendKeys(dobValue);
           
            Thread.sleep(2000);
            driver.findElement(annualIncome).sendKeys(annualInc);
            driver.findElement(email).sendKeys(emailVal);

            // Step 6: Select dropdown values
            selectDropdownValue(maritalStatusDropdown, maritalStatus);
            selectDropdownValue(occupationDropdown, occupation);
            selectDropdownValue(lifeStageDropdown, lifeStage);
            selectDropdownValue(investmentGoalDropdown, investGoal);
            selectDropdownValue(riskAppetiteDropdown, riskAppetite);

            // Step 7: Select gender
            driver.findElement(genderRadio).click();

            // Step 8: Proceed
            driver.findElement(proceedBtnAfterForm).click();
            Thread.sleep(3000);
            
            // enter investement amount
            
            WebElement investAmt = driver.findElement(investment_Amount);

         // Select all text (Ctrl + A)
         investAmt.sendKeys(Keys.CONTROL + "a");

         // Clear the field
         investAmt.sendKeys(Keys.DELETE);

         // Enter new value
         investAmt.sendKeys(Investment_amount);
         Thread.sleep(3000);
         
         
            // Select PPT, pt, and benefit option
            selectDropdownValue(investment_Frequency, investement_frequency);
            selectDropdownValue(investement_Term, investement_term);
            selectDropdownValue(policy_Term, policy_term);
            selectDropdownValue(benefit_Option, beneft_option);
            
            //Click on the Generate button in the quote page
            driver.findElement(generate_btn_in_quotePage).click();


            
            
            // Step 9: Hide Variants and View Details
            try {
                wait.until(ExpectedConditions.elementToBeClickable(hideVariantsBtn)).click();
                Thread.sleep(2000);
                wait.until(ExpectedConditions.elementToBeClickable(viewDetailsBtn)).click();
                Thread.sleep(2000);
            } catch (Exception e) {
                System.out.println("⚠️ Variants or Details button not found for row " + i);
            }

            // Step 10: Validation
            boolean result;
            try {
                wait.until(ExpectedConditions.presenceOfElementLocated(By.xpath("//h2[contains(text(),'Product Details')]")));
                result = true;
            } catch (Exception e) {
                result = false;
            }

            // Write Pass/Fail to Excel
            ExcelUtils.setCellData(result ? "Pass" : "Fail", i, 20);
        }
    }

    // Helper for dropdowns
    private void selectDropdownValue(By locator, String value) throws InterruptedException {
        Actions act = new Actions(driver);
        WebElement dropdown = wait.until(ExpectedConditions.elementToBeClickable(locator));
        dropdown.click();
        Thread.sleep(1000);
        act.sendKeys(value).sendKeys(Keys.ENTER).perform();
        Thread.sleep(1000);
    }

    @AfterClass
    public void tearDown() {
        if (driver != null) driver.quit();
    }
}
