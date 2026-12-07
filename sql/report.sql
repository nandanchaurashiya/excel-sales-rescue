SELECT treatment, SUM(lines) AS lines, SUM(cents) AS cents
FROM summary GROUP BY treatment ORDER BY treatment
