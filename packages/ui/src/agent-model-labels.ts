import { normalizeLang, type Lang } from '@neuprose/i18n'

const labels = {
  zh: ['任务模型', '写作', '长文规划', '请求模型', '支持图片', '仅文本', '未记录模型'],
  'zh-TW': ['任務模型', '寫作', '長文規劃', '請求模型', '支援圖片', '僅文字', '未記錄模型'],
  en: ['Task model', 'Writing', 'Long-form planning', 'Request models', 'Supports images', 'Text only', 'Model unrecorded'],
  ar: ['نموذج المهمة', 'الكتابة', 'تخطيط النص المطوّل', 'نماذج الطلبات', 'يدعم الصور', 'نص فقط', 'النموذج غير مسجّل'],
  cs: ['Model úlohy', 'Psaní', 'Plánování delšího textu', 'Modely požadavků', 'Podporuje obrázky', 'Pouze text', 'Model nezaznamenán'],
  de: ['Aufgabenmodell', 'Schreiben', 'Langtextplanung', 'Anfragemodelle', 'Unterstützt Bilder', 'Nur Text', 'Modell nicht erfasst'],
  es: ['Modelo de tarea', 'Escritura', 'Planificación de textos largos', 'Modelos solicitados', 'Admite imágenes', 'Solo texto', 'Modelo sin registrar'],
  fr: ['Modèle de tâche', 'Rédaction', 'Planification de textes longs', 'Modèles des requêtes', 'Accepte les images', 'Texte uniquement', 'Modèle non enregistré'],
  he: ['מודל המשימה', 'כתיבה', 'תכנון טקסט ארוך', 'מודלים בבקשות', 'תומך בתמונות', 'טקסט בלבד', 'המודל לא נרשם'],
  hi: ['कार्य मॉडल', 'लेखन', 'लंबे लेख की योजना', 'अनुरोध मॉडल', 'छवियाँ समर्थित', 'केवल पाठ', 'मॉडल दर्ज नहीं है'],
  id: ['Model tugas', 'Menulis', 'Perencanaan teks panjang', 'Model permintaan', 'Mendukung gambar', 'Hanya teks', 'Model tidak tercatat'],
  it: ['Modello per il compito', 'Scrittura', 'Pianificazione di testi lunghi', 'Modelli richiesti', 'Supporta immagini', 'Solo testo', 'Modello non registrato'],
  ja: ['タスクモデル', '執筆', '長文の構成', 'リクエストモデル', '画像対応', 'テキストのみ', 'モデル記録なし'],
  ko: ['작업 모델', '작성', '장문 계획', '요청 모델', '이미지 지원', '텍스트만', '모델 기록 없음'],
  ms: ['Model tugasan', 'Penulisan', 'Perancangan teks panjang', 'Model permintaan', 'Menyokong imej', 'Teks sahaja', 'Model tidak direkodkan'],
  nl: ['Taakmodel', 'Schrijven', 'Lange teksten plannen', 'Aangevraagde modellen', 'Ondersteunt afbeeldingen', 'Alleen tekst', 'Model niet vastgelegd'],
  pl: ['Model zadania', 'Pisanie', 'Planowanie długiego tekstu', 'Modele żądań', 'Obsługuje obrazy', 'Tylko tekst', 'Nie zapisano modelu'],
  pt: ['Modelo da tarefa', 'Escrita', 'Planeamento de textos longos', 'Modelos dos pedidos', 'Suporta imagens', 'Só texto', 'Modelo não registado'],
  ru: ['Модель задачи', 'Написание текста', 'Планирование длинного текста', 'Модели запросов', 'Поддерживает изображения', 'Только текст', 'Модель не записана'],
  th: ['โมเดลของงาน', 'การเขียน', 'การวางแผนงานเขียนยาว', 'โมเดลที่ส่งคำขอ', 'รองรับรูปภาพ', 'ข้อความเท่านั้น', 'ไม่ได้บันทึกโมเดล'],
  tr: ['Görev modeli', 'Yazma', 'Uzun metin planlama', 'İstek modelleri', 'Görselleri destekler', 'Yalnızca metin', 'Model kaydedilmedi'],
  vi: ['Mô hình tác vụ', 'Viết', 'Lập dàn ý văn bản dài', 'Mô hình yêu cầu', 'Hỗ trợ hình ảnh', 'Chỉ văn bản', 'Chưa ghi mô hình'],
} as const satisfies Record<Lang, readonly [string, string, string, string, string, string, string]>

export function agentModelLabels(lang?: Lang) {
  const [task, writing, planning, usage, vision, text, unknown] = labels[lang ?? normalizeLang(typeof document === 'undefined' ? 'en' : document.documentElement.lang || 'zh')]
  return { task, writing, planning, usage, vision, text, unknown }
}
