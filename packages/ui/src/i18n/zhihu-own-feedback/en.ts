import type zh from './zh'

const labels = {
  heading: "Feedback on your published work",
  description: "Read past work from the account that owns the Access Secret. Comments come from the selected published work and can inform this draft.",
  list: "Read my published work",
  comments: "Read comments on this work",
  clear: "Revoke access",
  partial: "The platform did not supply a usable next page.",
  emptyWorks: "No eligible published work was returned.",
  emptyComments: "This page returned no comments.",
} satisfies Record<keyof typeof zh, string>

export default labels
