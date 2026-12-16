---
name: first-principles-problem-solver
description: Break a hard, stuck or high-stakes problem down to verified facts and rebuild an original solution from them, instead of copying how it has always been done. Six steps - define the solution-neutral goal, separate facts from assumptions, dig to the root cause with 5 Whys, compare against the minimum viable version, rebuild from facts only, then de-risk the single most critical belief with a cheap test. Use when the user is stuck after conventional fixes failed, faces a large, expensive or hard-to-reverse decision, questions an inherited rule or "industry standard", or asks to "think from first principles", "challenge assumptions", "start from scratch", "why do we do it this way", "what is the cheapest possible version" or "rethink this from the ground up". 中文觸發：第一性原理、從根本重新思考、拆解假設、打破慣例、為什麼一定要這樣做、從零開始想、最小可行版本、重大決策卡關。Not for routine, low-stakes or easily reversible choices.
---

# First Principles Problem Solver

Most decisions are made by analogy: copy what worked before, or what everyone else does. That is fast and usually fine. It fails when the problem is new, when the copied approach carries hidden waste, or when the inherited rule no longer fits. First principles thinking strips a problem down to facts that cannot be broken down further and rebuilds a solution from those facts alone.

## When to use it, and when not to

Use it when at least one of these is true:

- The user is stuck on a hard, new or complex problem and conventional methods have already failed.
- The decision is large, expensive or difficult to undo.
- The current approach is followed only because "that is how it has always been done".

Do not use it for routine, low-stakes or easily reversible choices (which standard tool to pick, how to boil an egg). Analogy is faster there, and the full method costs more than it saves. If the request is borderline, say so in one line and offer the short version: Step 1, Step 2 and Step 6 only.

### Neighbouring skills

- A vague KPI or business-performance problem that needs a MECE (Mutually Exclusive, Collectively Exhaustive) issue tree and falsifiable hypotheses → `consulting-master`.
- The user wants their plan stress-tested by being questioned, one decision at a time → `grilling` or `sz-grilling`.
- This skill is for rebuilding the solution itself from facts. It can hand its output to either of the above.

## Workflow

Do the steps in order. Show your work at each step, because the user has to be able to challenge any fact or assumption you classify. If key information is missing, ask for it before Step 2 rather than inventing facts.

### Step 1: Define the problem and the true goal

1. **State the core goal in a solution-neutral way.** Describe the outcome, not the tool. "Create a hole in the wall", not "buy a drill". "Customers can get an answer within an hour", not "build a chatbot". If the user's goal already names a solution, ask what that solution is for, and keep asking until the goal no longer names one.
2. **Deconstruct inherited limits.** List the rules and constraints that surround the problem. For each one, ask who created it, when, and whether the original context still applies. A constraint whose original reason has disappeared becomes an assumption in Step 2.

### Step 2: Separate facts from assumptions

1. **List every current belief** about the problem: costs, constraints, user needs, "musts", industry norms, what has been tried.
2. **Classify each belief:**
   - **Fact:** a fundamental truth that cannot be broken down further and has been verified directly (a measurement, a law of physics, a contract term, a confirmed data point).
   - **Assumption:** a belief, opinion, estimate or inherited practice that has not been directly verified, however widely it is held.
3. **Run every belief that matters through the 5-question check** (below). Anything that fails is an assumption.
4. **Set the assumptions aside.** Keep only the core facts for Steps 3 to 5. Do not delete the assumptions: record them, because one of them may turn out to be true and Step 6 tests the riskiest.

When unsure, classify a belief as an assumption. A fact wrongly discarded costs a test in Step 6; an assumption wrongly kept poisons the whole rebuild.

### Step 3: Dig to the root cause (5 Whys)

1. **Ask "why?" iteratively**, up to five times, until you reach a cause that can be changed directly. Stop earlier if you hit a fact or a cause the user controls. Write the chain out so each link can be checked.
2. **Break the problem into its component parts:** raw materials, base actions, essential inputs, key metrics. For each component, record its basic cost, time or effort where you can.

### Step 4: Compare against the minimum viable version

1. **Define the baseline:** the simplest, fastest or cheapest version of a solution built only from the core facts and components. Price it out from the components, not from what the market charges.
2. **Measure the gap** between the current or conventional approach and that baseline. The gap is where habit, overhead, middlemen and fluff live. Name each source of the gap.

### Step 5: Rebuild the solution from first principles

1. **Synthesize from facts only.** Design 2 to 3 alternative solutions using only the verified facts and the baseline requirements. Each option must trace back to specific facts.
2. **Do not benchmark early.** Do not compare the designs against existing industry standards or competitors until the rebuild is complete. Early benchmarking pulls the design back toward the analogy you are trying to escape.
3. **Explain it simply.** Describe each option in plain words with no jargon. If you cannot, the breakdown is incomplete: go back to Step 2 or Step 3.
4. Only now, compare the options with the conventional approach, and say where each one is better, worse or untested.

### Step 6: Validate the core belief (de-risking)

1. **Find the key vulnerability:** the single most critical belief or assumption the preferred option depends on. If it is wrong, the plan fails.
2. **Design a small-scale experiment** that tests that belief cheaply, quickly and with low risk, before major resources are committed. State what result would confirm it, what result would kill it, the cost, and the time needed.

## The 5-question assumption check

Run each important belief through these questions:

1. **How do I know this is true?** Is it proven, or does everyone just say so?
2. **Where did this belief come from?** Trace it back to its origin.
3. **Who gains if I believe it?** Look for incentives or bias, such as vendors, incumbents or internal politics.
4. **What would prove it wrong?** Name the falsification condition.
5. **What would I do if it were not true?** This often reveals the alternative path.

## Output format

Present the breakdown to the user with these sections, in this order. A fill-in template is in `references/output-template.md`.

1. **Problem statement and true goal:** the exact goal, stated without implying a tool or solution.
2. **Core facts identified:** a bulleted list of verified, non-decomposable facts, each with its source or how it was verified.
3. **Assumptions eliminated:** a bulleted list of discarded beliefs and habits, each with the reason it failed the 5-question check.
4. **Root cause chain:** the 5 Whys, one line per "why".
5. **Deconstructed components:** a table of the base components with their cost, time or effort, compared with the total of the current approach, and the gap.
6. **Rebuilt solution options:** 2 to 3 options built only from the facts, each explained in plain language and traced to the facts it uses.
7. **Validation test plan:** one low-cost experiment for the primary dependency, with success and failure criteria, cost and timeline.

Keep each section tight. Mark clearly anything that is an estimate rather than a verified fact. Reply in the user's language; in this repository that means Traditional Chinese (Taiwan), keeping technical terms in English with a Chinese gloss.
