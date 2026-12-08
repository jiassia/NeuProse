import type zh from './zh'

export default {
  title: 'Marketplace',
  all: 'Semua',
  official: 'Resmi',
  community: 'Komunitas',
  search: 'Cari Skill, server MCP, atau penerbit',
  submit: 'Ajukan ekstensi',
  source: 'Lihat sumber',
  install: 'Instal',
  installed: 'Terinstal',
  manage: 'Kelola',
  offline: 'Menampilkan salinan katalog yang tersedia.',
  empty: 'Tidak ada ekstensi yang cocok.',
  tokenRequired: 'Tambahkan token autentikasi di pengaturan MCP sebelum terhubung.',
  loading: 'Memuat marketplace…',
  failed: 'Tindakan gagal.',
  refresh: 'Muat ulang',
} satisfies Record<keyof typeof zh, string>
