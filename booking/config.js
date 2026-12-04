/* ตั้งค่าระบบรับข้อมูลยอดจอง — แก้ไฟล์นี้ไฟล์เดียว ใช้ร่วมกันทั้ง 3 ลิ้ง */
window.HBK_CONFIG = {
  // วาง Web app URL ของ Google Apps Script (ลงท้ายด้วย /exec) ระหว่างเครื่องหมาย ''
  // ถ้าเว้นว่าง ระบบจะทำงานใน "โหมดทดลอง" (ข้อมูลเก็บเฉพาะในเครื่อง)
  API_URL: 'https://script.google.com/macros/s/AKfycbxnyPrA_PyllvCILEZvWPqoOD5l-ZeJBpY3wD5aBC2sT3lRfCzYCXf7sJ28GB4rd8PI/exec',

  // ตาราง TIER ในฟอร์ม Export (ไม่บังคับ) — เรียงแถว 4XL,3XL,2XL,XL,L,M,S,SS
  // แต่ละแถว: [Minimum Year Target, SS, S, A, B, C]  เช่น [1000, 9000, 7000, 5000, 3000, 1000] (ตัวเลขสมมติ)
  TIER: null
};
