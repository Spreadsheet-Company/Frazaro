# The docshelf

*An index, not a document. The files here are written for three readers
who rarely need each other's: someone **using** Frazaro, someone
**building** it, and someone **evaluating** whether to bet on it. Nothing
moved to make this list — the folder is still flat — and every entry below
is one sentence and a link. Where a summary and its document disagree, the
document is right.*

---

## If you are using Frazaro

- **[FRAZARO_Q_AND_A.md](FRAZARO_Q_AND_A.md)** — Questions and brief
  answers on how Frazaro works under the hood, the plain ones first and the
  particular ones last, each ending with where to read more; it begins with
  this reader and ends with the other two.
- **[DEPLOY.md](DEPLOY.md)** — Which of the two downloads to take, how to
  install it, and how to remove it again.
- **[SUPPORT.md](SUPPORT.md)** — Where to report something broken,
  confusing, or missing, and what response to expect.
- **[SECURITY.md](SECURITY.md)** — Where to report a *vulnerability*
  instead, and the response commitment that comes with it.
- **[RELEASES.md](RELEASES.md)** — What changed in each release, newest
  first, written before the release rather than after it.
- **[GRAMMAR_SINCE.md](GRAMMAR_SINCE.md)** — Which release each sentence
  you can write first worked in.
- **[IMMEDIATE.md](IMMEDIATE.md)** — If you know VBA: the commands for the
  Immediate window that list, explain and reload what Frazaro understands.

## If you are building Frazaro

- **[BETA_ROADMAP.md](BETA_ROADMAP.md)** — The current plan: open items
  only, one paragraph each, filed under the department accountable for
  them; a closed item leaves the day it closes.
- **[BETA_REARVIEW.md](BETA_REARVIEW.md)** — The rear-view mirror: the
  mission argument, every standing decision with its reasoning, every
  item's full scoping and build record, and the ledger of closed items
  moved off the roadmap.
- **[TESTING.md](TESTING.md)** — The six verification passes a change to
  the grammar, a phrasebook, or the runtime has to survive, in order.
- **[REBUILD.md](REBUILD.md)** — What the modules in `src/` should be
  shaped like if they were written again from nothing.
- **[ID_REGISTRY.md](ID_REGISTRY.md)** — The register that makes "a retired
  item ID is never re-minted" mechanical rather than remembered.
- **[INTRINSICS.md](INTRINSICS.md)** — The VBA behaviours a non-VBA port of
  the translator would have to reproduce exactly.
- **[THREAT_MODEL.md](THREAT_MODEL.md)** — What a program may reach, what a
  phrasebook may reach, and who is trusted at each layer.
- **[CUTS.md](CUTS.md)** — Where the code splits into modules and where the
  licence splits into territories.
- **[LESSONS.md](LESSONS.md)** — Why each of the project's disciplines
  exists, told as the bug that created it.
- **[TRENCHES.md](TRENCHES.md)** — The same history one layer below the
  language: the ground-up debugging campaigns the runtime cost.
- **[PROTOCOL.md](PROTOCOL.md)** — The study before the viewport
  (`KERNEL.3`, `SD-29`): the fixture with its planted defects, the task
  sheet in two halves, the protocol that runs them on the page beside Excel
  against Excel alone, the renderer benchmark, the decision rule written
  before the first run, and the result table, blank until the owner runs it.

## If you are evaluating Frazaro

*Reviews the project commissioned against its own blind spots, plus the two
that argue the commercial case. An IT reviewer deciding whether to allow the
add-in on a managed machine wants [THREAT_MODEL.md](THREAT_MODEL.md) and
[SECURITY.md](SECURITY.md) above instead.*

- **[CONSULTANT.md](CONSULTANT.md)** — An outside project-management
  assessment of the beta, written nine days before the `0.5.0` target.
- **[AUDIT.md](AUDIT.md)** — The master roadmap read against the project's
  own philosophy essay, with the antithesis argued in borrowed uniforms.
- **[PREMORTEM.md](PREMORTEM.md)** — The coroner's report, filed in advance:
  what killed the project, written as though it already had.
- **[ADVOCATUS.md](ADVOCATUS.md)** — The devil's advocate, retained against
  the project's own premises.
- **[CONTINUITY.md](CONTINUITY.md)** — The successor's audit: what survives
  the owner.
- **[VIABILITY.md](VIABILITY.md)** — The accountant's report: the win
  condition, priced.
- **[SUBSTRATE.md](SUBSTRATE.md)** — The platform historian's survey of the
  ground this is built on, and how that ground has moved before.
- **[VENTURE.md](VENTURE.md)** — The commercial case, written for outside
  capital, and carrying its own edit-before-distributing warning at the top.
- **[MARKETING.md](MARKETING.md)** — The operating manual for finding the
  people who will break the beta.
- **[VOX_POPS.md](VOX_POPS.md)** — Invented man-on-the-street reactions,
  filed as predictions to be replaced by real ones, verbatim, as they arrive.
- **[CONTEMPLATIONS.md](CONTEMPLATIONS.md)** — Append-only thought
  experiments: the questions that are not yet items and the arguments that
  are not yet decisions.
- **[SPITBALLS.md](SPITBALLS.md)** — Fun, non-business things Frazaro could
  do that nobody has asked for yet, each with what it stands on and its
  catch.
- **[OPTIMIZATION.md](OPTIMIZATION.md)** — Optimizing Spreadsheets: working
  notes toward a white paper on answer-set optimisation inside Excel, with
  predictions written before the measurements that test them.
- **[SINGULARITY.md](SINGULARITY.md)** — The summit: a spreadsheet that
  answers a manager as an analyst would, defined as a test it can pass or
  fail, and the road there from the current release, stage by stage.
- **[HORIZON.md](HORIZON.md)** — The horizon past the summit: what a spreadsheet
  is seventy years after the Singularity and what it does that the Analyst
  ex Machina cannot, every idea marked science or fiction; then the host
  question (add-in, competitor, or compiler), what Frazaro is becoming, and
  the build origin: a host-free core, its doors, and the slices that get there.

## Also in this folder

- **[archive/](archive/)** — The six alpha roadmaps and the original
  session-bootstrap brief, superseded and kept for the trail.
- **[metameta/](metameta/)** — The philosophy essays the roadmap's ordering
  doctrine is argued in, and a Kierkegaard pastiche written against them.
- **[sententiae.txt](sententiae.txt)** — Forty one-line formulae of the
  project's own argument, in successive drafts.

## Not in this folder

At the repository root, because a visitor arriving from GitHub sees them
before they see `docs/`:

- **[README.md](../README.md)** — What Frazaro is, what works today, and the
  open security items a downloader should hear from that page rather than
  from the roadmap.
- **[CONTRIBUTING.md](../CONTRIBUTING.md)** — The DCO sign-off, what to
  expect from a patch, and the kernel's six seams with the oracle each one
  answers to.
- **[MAINTAINERS.md](../MAINTAINERS.md)** — Who answers for which paths, by
  seam, and the contract files a change to which needs both sides present.
- **[distros/english/README.md](../distros/english/README.md)** — What a
  distro is (the folder the build tools take: the manifest's directives,
  the three doors that read it, the terms per kind of file) and how to make
  your own (`KERNEL.2`).
- **[conformance/README.md](../conformance/README.md)** — The treaty that holds
  every implementation of the language to the one corpus in `scripts/`: the
  oracles, the command-line contract, and how the runner proves itself.
- **[cli/README.md](../cli/README.md)** — The command-line door, `frazaro`:
  every command with its arguments, output, exit codes and refusals, what
  each answers to on the Frazaro tab, and a tour on the repository's own files.
- **[web/CALLOSUM.md](../web/CALLOSUM.md)** — Beside the web page it scopes:
  the sitting of 2026-10-05 on the Frazaro spreadsheet, a two-pane application
  in Elm's shape whose grid is only a view of the sentences; with the forecast
  at a year and ten, the reflect feature read as a Lisp, and seven tectonic
  moves beyond the roadmap and `HORIZON.md`. Written in `HORIZON.md`'s
  register and marks; nothing in it is an item.
- **[TRADEMARK.md](../TRADEMARK.md)**, **[OUTPUT-EXCEPTION.md](../OUTPUT-EXCEPTION.md)**,
  **[PHRASEBOOK-TERMS.md](../PHRASEBOOK-TERMS.md)** — The name; why your
  workbook does not inherit the licence of the code Frazaro writes into it;
  and the four sentences an organization's counsel will ask about
  phrasebooks.
- **[LICENSE](../LICENSE)**, **[LICENSES/](../LICENSES/)**,
  **[NOTICE](../NOTICE)**, **[REUSE.toml](../REUSE.toml)** — Four licence
  territories in one repository, with a per-file map and no directory moves.
