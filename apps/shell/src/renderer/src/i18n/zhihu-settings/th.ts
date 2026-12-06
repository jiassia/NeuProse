import type zh from './zh'

const labels = {
  section: "แหล่งความรู้ภายนอก",
  enable: "เปิดใช้ Zhihu",
  keyLink: "รับรหัสลับการเข้าถึง",
  docsLink: "เอกสารทางการ",
  testHint: "ตรวจสอบโควตาได้ฟรี การค้นหาและคำขออื่นอาจมีค่าใช้จ่าย",
  draftTest: "ทดสอบรหัสที่กรอก",
  savedTest: "ทดสอบข้อมูลรับรองที่บันทึก",
  sessionStorage: "ใช้ได้เฉพาะเซสชันนี้ โปรดกรอกใหม่หลังเริ่มแอปอีกครั้ง",
  systemStorage: "เข้ารหัสโดยระบบ",
  refreshQuota: "รีเฟรชโควตา",
  quota: "โควตาฟรีวันนี้",
  unknown: "ไม่ทราบ",
  off: "ปิดใช้งาน",
  pending: "ยังไม่ตรวจสอบ",
  connected: "เชื่อมต่อแล้ว",
  unavailable: "ไม่พร้อมใช้งาน",
  restricted: "ไม่มีสิทธิ์",
  exhausted: "ใช้โควตาหมดแล้ว",
  unsupported: "ไม่มีในรุ่นนี้",
  clockHint: "ตรวจสอบรหัสลับและเวลาของระบบ",
  search: "ค้นหา Zhihu",
  answers: "ข้อความบางส่วนจากคำตอบ",
  questions: "คำถามตามหัวข้อ",
  webSearch: "ค้นหาเว็บ",
  hotList: "รายการยอดนิยม Zhihu",
  creator: "เนื้อหาและความคิดเห็นของฉัน",
  zhida: "Zhihu Zhida",
  connection: "สถานะการเชื่อมต่อ",
} satisfies Record<keyof typeof zh, string>

export default labels
