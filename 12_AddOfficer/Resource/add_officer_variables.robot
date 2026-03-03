*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/loginadmin
${Chrome}             Chrome
${LogInputEmail}      //input[@id='email']
${LogInputPassword}   //input[@id='password'] 
${BtnLogin}           //button[contains(text(),'เข้าสู่ระบบ')]
${a_AddOfficer}       //a[contains(text(),'เพิ่มเจ้าหน้าที่')]
${InputFN}            //input[@id='firstName']
${InputLN}            //input[@id='lastName']
${InputId}            //input[@id='email']
${InputPW}            //input[@id='password']
${BtnAddOfficer}      //button[contains(text(),'เพิ่มเจ้าหน้าที่')]
${ExcelData}          12_Data_AddOfficer.xlsx
${row_end}            38
${HomeTitle}          จองหอพักในมหาวิทยาลัยแม่โจ้