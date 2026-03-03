*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/login
${Chrome}             Chrome
${locIdCard}          //input[@id='idCard']
${locPass}            //input[@id='password']
${BtnlocLogin}        //button[contains(text(),'เข้าสู่ระบบ')]
${BtnCancel}          //button[contains(text(),'ยกเลิกการจอง')]
${locStatus}          //div[@class="student-info mb-4"]/p[6]
${ExcelData}          03_Data_CancelBooking.xlsx
${row_end}            7