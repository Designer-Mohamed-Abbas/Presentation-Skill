# RESEARCH: finding and verifying content

## Rule zero
Never invent facts, statistics, quotes, citations or URLs. If something cannot be verified, either leave it out, label it (`estimate`, `interpretation`, `illustrative`), or tell the user it is unverified.

## Tools you actually have
Web search and fetch (when available in the session), and the user's own files. The scripts in this skill cannot browse; `project_state.py` only *records* what you tell it. Search before writing anything about current events, prices, laws, "latest" anything, or any statistic. If search is unavailable, say so and restrict yourself to well-established facts, labelled as unchecked.

## Source hierarchy
1. Primary/official: government and statistical agencies, international organisations, regulators, the original dataset or paper, company filings.
2. Peer-reviewed and institutional research.
3. Reputable secondary reporting that names its primary source (follow the link to the primary).
4. Aggregators and encyclopedias: **discovery only**. Use them to find the primary source, then cite that.
Forums, SEO listicles and unsourced social posts are not sources.

## The 10 research references
| # | Site | Use it for | Caveat |
|---|---|---|---|
| 1 | Google Search - https://www.google.com/ | discovery; finding primary documents | rankings are not authority |
| 2 | Wikipedia - https://www.wikipedia.org/ | orientation, terminology, leads to references | cite the references, not the article |
| 3 | Google Scholar - https://scholar.google.com/ | papers, citation counts, methods | check peer-review status and date |
| 4 | Statista - https://www.statista.com/ | statistics overviews | many figures are paywalled/secondary; trace to original publisher |
| 5 | World Bank Open Data - https://data.worldbank.org/ | development, economy, country indicators | note indicator definition and year |
| 6 | Our World in Data - https://ourworldindata.org/ | long-run global trends, with sourced charts | cite the underlying source it names |
| 7 | UNdata - https://data.un.org/ | UN agency statistics | check latest year available |
| 8 | OECD Data - https://data.oecd.org/ | member-country economic/social data | country coverage is OECD-biased |
| 9 | Kaggle - https://www.kaggle.com/ | datasets for analysis | provenance varies widely; verify origin and licence |
| 10 | Google Dataset Search - https://datasetsearch.research.google.com/ | locating datasets | it indexes, it does not vouch |

## Procedure
1. Write the questions the deck must answer. Search each separately (broad then narrow; several differently worded queries).
2. For every number, date, ranking or quote that will appear on a slide: open the original (fetch the page, do not trust the snippet), confirm the figure, the unit, the **data year** and the **publication date** (they differ).
3. Record it:
   `python3 scripts/project_state.py --dir PROJECT note add --claim "..." --title "..." --publisher "..." --url https://... --published 2025-03-01 --data-date 2024 --status verified`
   Statuses: `verified` (confirmed in an authoritative source), `unverified`, `estimate`, `interpretation`.
4. `note check` exits non-zero while any claim is unverified or lacks a URL/publisher/date. Fix or relabel before delivery.
5. `note refs --out refs_slide.json` produces a `references` slide entry from **verified** claims only; paste it into the spec.
6. On the slide, put the source in the `source` field (short: "Source: World Bank, 2024") and keep full detail on the references slide.
7. Conflicting sources: say so, show the range or pick the more authoritative one and note why. Do not average silently.
8. Quotes: under 15 words, attributed, verified at the source. Paraphrase otherwise. Do not reproduce lyrics, poems, or long passages.

## Research notes file
`research_notes.json` per project, fields per claim: claim, source_title, publisher, url, published, data_date, status. Keep it with the project; it is the audit trail.

## Presenting uncertainty
Label estimates ("projection"), distinguish correlation from cause, give the date of data. If the user's topic is contested, present the main positions fairly and cite each.
