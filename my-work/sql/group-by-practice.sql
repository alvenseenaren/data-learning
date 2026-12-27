-- GROUP BY practice on the hiring_funnel table (Dec 25)

-- SQL-G2: How many candidates and what average salary expectation (USD) for each position?
SELECT position, count(*), avg(salary_expectation_usd)
 FROM hiring_funnel
  GROUP BY position
   ORDER BY avg(salary_expectation_usd) DESC;

-- SQL-G4: What is the longest time in process (days) for Data Analyst and QA Engineer? (22 and 30)
SELECT position, max(days_in_process),count(*)
 FROM hiring_funnel
  WHERE position IN('Data Analyst','QA Engineer')
   GROUP BY position
    ORDER BY max(days_in_process);

-- SQL-K3: For each position, how many candidates and how many reached Interview, Offer or Hired? (17 in total)
SELECT position, SUM(CASE WHEN stage_reached IN ('Interview', 'Offer', 'Hired') THEN 1 ELSE 0 END),count(*)
 FROM hiring_funnel
  GROUP BY position
   ORDER BY count(*);
