import type zh from './zh'

const labels = {
  heading: "Maklum balas pada karya yang diterbitkan",
  description: "Komen datang daripada karya pilihan dalam akaun pemilik rahsia akses. Komen boleh digunakan sebagai rujukan untuk draf ini.",
  list: "Baca karya saya",
  comments: "Baca komen",
  clear: "Tarik balik akses",
  partial: "Platform tidak memberikan halaman seterusnya yang sah.",
  emptyWorks: "Tiada karya yang layak.",
  emptyComments: "Tiada komen pada halaman ini.",
} satisfies Record<keyof typeof zh, string>

export default labels
