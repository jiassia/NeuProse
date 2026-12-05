import type zh from './zh'

const labels = {
  heading: "Feedback op je gepubliceerde werk",
  description: "De opmerkingen horen bij het geselecteerde werk van het account dat de toegangssleutel bezit. Je kunt ze als referentie toevoegen aan dit concept.",
  list: "Mijn publicaties lezen",
  comments: "Reacties lezen",
  clear: "Toegang intrekken",
  partial: "Het platform leverde geen bruikbare volgende pagina.",
  emptyWorks: "Geen passende publicaties gevonden.",
  emptyComments: "Deze pagina bevat geen reacties.",
} satisfies Record<keyof typeof zh, string>

export default labels
