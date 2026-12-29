# Hiring funnel: project journal
## Description
Practice data: 60 candidates, not a real company.

## 2026-12-29: Recruiter or source?

**Task** :Check source and recruiter's hires.

**Done** :I checked if hires depend on the recruiter or on the source

**Conclusion** :
Maksym has 4 hires, but 3 of them are referrals.

Without referrals:

- Iryna: 2 hires out of 17 candidates
- Maksym: 1 out of 12
- Olena: 1 out of 23

Olena didn't have any referrals. We have 8 hires in total, and half of them are referrals. So the source may matter more than the recruiter, but 8 hires is a small sample.

**Next step:** split referrals equally between all three recruiters and compare the results in 2–3 months.


## 2026-12-29: The lost hire

**Task:** Compare total hires by recruiter and by source.

**Done:** The numbers of hires didn't match. I found that LinkedIn was written in two ways, so I used `LOWER(TRIM(source))` to combine them.

**Conclusion:** Before cleaning, LinkedIn had 20 candidates and 0 hires. After cleaning, it had 21 candidates and 1 hire. If I hadn't spotted this, we would have wrongly decided that this source is totally useless.

## 2026-12-29: Do Olena's candidates get stuck more often?

**Task:** Check the hypothesis: Olena's candidates get stuck at Applied or Screening more often than others.

**Done:** I calculated the percentage of stuck candidates for each recruiter.

**Conclusion:** The hypothesis was not confirmed: 74% for Olena and 70% for the others, which is about one candidate. Each recruiter has around 20 candidates and a similar rate. So it's probably not just Olena's problem. There may be a problem in the whole recruitment process.


## How AI was used

I wrote the queries and conclusions. Claude gave hints, asked questions and corrected my English.
