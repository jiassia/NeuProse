import type zh from './zh'

const labels = {
  heading: "ความคิดเห็นต่อผลงานที่เผยแพร่แล้ว",
  description: "ความคิดเห็นมาจากผลงานที่เลือกในบัญชีเจ้าของรหัสลับ และเพิ่มเป็นข้อมูลอ้างอิงในฉบับร่างนี้ได้",
  list: "อ่านผลงานของฉัน",
  comments: "อ่านความคิดเห็น",
  clear: "เพิกถอนสิทธิ์",
  partial: "แพลตฟอร์มไม่ได้ส่งหน้าถัดไปที่ใช้งานได้",
  emptyWorks: "ไม่พบผลงานที่รองรับ",
  emptyComments: "ไม่มีความคิดเห็นในหน้านี้",
} satisfies Record<keyof typeof zh, string>

export default labels
