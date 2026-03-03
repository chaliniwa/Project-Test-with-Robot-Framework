*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/loginadmin
${BROWER}             Chrome
${locEmail}           //input[@id='email']
${locPass}            //input[@id='password']
${locLoginBtn}        //button[contains(text(),'เข้าสู่ระบบ')]
${a_Officer}          //a[contains(text(),'รายชื่อเจ้าหน้าที่')]
${table}              //table[@class="officer-table"]
${ExcelData}          14_Choice_ RemoveOfficer.xlsx
${total_rows}         3