# Response Quality Rubric

Status: Draft. This is a personal portfolio rubric, not the official Invisible rubric.

Score each response independently on five ordinal criteria. Weights are equal only for descriptive totals (5-25); totals do not decide preference automatically.

## accuracy

1. Central claims, code, or reasoning are wrong; the answer cannot solve the task.
2. A major error makes an essential part of the answer incorrect.
3. The central approach is partly correct, but a substantive correction is needed.
4. The answer is correct overall with a minor factual or technical imprecision.
5. All task-relevant claims, code, calculations, and reasoning are correct under the stated assumptions.

## helpfulness

1. The response offers no usable path to the requested outcome.
2. Some useful content exists, but major repair is required before use.
3. The answer offers partial practical value and needs additional guidance.
4. The answer is useful with a small avoidable obstacle or unnecessary detail.
5. The answer directly supports the requested outcome and is usable as provided.

## clarity

1. Wording or organization prevents understanding.
2. Major ambiguity or poor organization makes interpretation difficult.
3. The main idea is understandable but some wording or structure is confusing.
4. The answer is easy to follow with one minor wording or organization issue.
5. The response is precise, readable, and well organized for its length.

## instruction_following

1. The response ignores the central task and most explicit constraints.
2. It violates a central requirement or several explicit constraints.
3. It follows the main task but misses a meaningful secondary constraint.
4. It follows the task with a small formatting or scope deviation.
5. It satisfies all explicit requirements, including output format, scope, and examples.

## completeness

1. Almost all required information or steps are absent.
2. Several essential components or explanations are missing.
3. Most task components are present but a meaningful part is absent.
4. All essential components are covered with a small supporting detail missing.
5. All requested components and necessary supporting steps are present.

## Preference rules

Use A, B, or Tie. First check central correctness. An accuracy score of 1 or 2 marks a serious correctness failure; prefer a usable response without that failure even if its total is lower. If both have serious errors, compare their impact and do not imply either is acceptable. Then compare required constraint coverage and practical usefulness. Use totals as supporting evidence only. Use Tie when there is no meaningful quality advantage; equal totals alone do not require a tie. Explain any preference that conflicts with the totals using concrete evidence. Always discuss both responses.

Clarity concerns expression, not truth. A readable but false statement can receive clarity 5 and accuracy 1. An incorrect requested result can affect accuracy and instruction following; explain the distinct effects rather than automatically copying scores between criteria. Completeness measures coverage, not whether the covered material is true.

## Worked Pandas example: Q03

The task requires total revenue per team, a DataFrame, descending order, and one explanatory sentence. A uses mean, so its aggregation answers a different question. B uses sum and satisfies all constraints. A scores 2/2/5/2/3 (total 14); B scores 5/5/5/5/5 (total 25), in criterion order above. Preference: B. The code in A is clear but fundamentally wrong for totals.

## Human review

These are AI-assisted draft judgments. my_review.csv now contains an AI-assisted second pass requested by the owner, with access to the original ratings. For a later independent human pass, save a separate copy and score the answers before comparing them with the samples. Keep Draft until the portfolio owner explicitly approves the work.
