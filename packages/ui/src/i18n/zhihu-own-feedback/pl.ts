import type zh from './zh'

const labels = {
  heading: "Opinie o Twoich publikacjach",
  description: "Komentarze pochodzą z wybranej publikacji na koncie właściciela klucza dostępu. Możesz dodać je do szkicu jako odniesienie.",
  list: "Odczytaj moje publikacje",
  comments: "Odczytaj komentarze",
  clear: "Cofnij dostęp",
  partial: "Platforma nie zwróciła prawidłowej następnej strony.",
  emptyWorks: "Brak odpowiednich publikacji.",
  emptyComments: "Na tej stronie nie ma komentarzy.",
} satisfies Record<keyof typeof zh, string>

export default labels
