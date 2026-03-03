*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/loginofficer
${Chrome}             Chrome
${LogInputEmail}      //input[@id='email']
${LogInputPassword}   //input[@id='password'] 
${BtnLogin}           //button[contains(text(),'เข้าสู่ระบบ')]
${a_Edit}             //a[contains(text(),'แก้ไขข้อมูลส่วนตัว')]
${EditInputFN}        //input[@id='firstName']
${EditInputLN}        //input[@id='lastName']
${EditInputPW}        //input[@id='password']
${BtnEdit}            //button[contains(text(),'แก้ไขข้อมูลเจ้าหน้าที่')]
${ErrorTxt}           //div[@class="error text-center"]
${ExcelData}          05_Data_EditProfile.xlsx
${row_end}            28
${HomeTitle}          จองหอพักในมหาวิทยาลัยแม่โจ้