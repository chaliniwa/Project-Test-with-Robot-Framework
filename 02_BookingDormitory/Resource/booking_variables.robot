*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/login
${Chrome}             Chrome
${locIdCard}          //input[@id='idCard']
${locPass}            //input[@id='password']
${BtnlocLogin}        //button[contains(text(),'เข้าสู่ระบบ')]
${BtnBook}            //button[contains(text(),'จองห้องพัก')]
${locStatus}          //div[@class="student-info mb-4"]/p[6]
${locTotalBook}       //div[@class="student-info mb-4"]/p[7]
${locSuccessMsg}      //div[contains(text(),'คุณได้ทำการจองหอพักเสร็จสิ้น')]
${ExcelData}          02_Data_BookingDormitory.xlsx
${row_limit}          17