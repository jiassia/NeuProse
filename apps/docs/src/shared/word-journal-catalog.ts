import data from './word-journal-catalog.json'
import { validateWordTemplate, type WordTemplate } from './word-templates'

export interface WordJournal {
  name: string
  aliases: string[]
  listedUrl?: string | null
  catalogId?: string
  variants: WordTemplate[]
}

export const wordJournalCatalog = data.journals.map(journal => ({
  ...journal,
  variants: journal.variants.filter(validateWordTemplate),
})) as WordJournal[]

export const featuredWordJournals = ['cn-jcip-template-current', 'int-plos-one-research-word']
  .flatMap(id => wordJournalCatalog.flatMap(journal => journal.variants).filter(template => template.id === id))
