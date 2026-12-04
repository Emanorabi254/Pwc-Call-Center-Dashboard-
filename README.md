<div align="center">

<img src="images/call_center_banner.png" alt="Call center agents banner" width="100%"/>

# 📞 PwC Call Center Performance Dashboard

**A 4-page interactive Excel dashboard that turns 5,000 call records into clear answers about speed, resolution, and customer satisfaction.**

![Excel](https://img.shields.io/badge/Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Power Query](https://img.shields.io/badge/Power_Query-C84B0A?style=for-the-badge)
![Power Pivot](https://img.shields.io/badge/Power_Pivot-7A2012?style=for-the-badge)
![DAX](https://img.shields.io/badge/DAX-F4A860?style=for-the-badge&labelColor=2B2B2B)
![VBA](https://img.shields.io/badge/VBA-2B2B2B?style=for-the-badge)

[Overview](#-the-big-picture) · [Dashboard Tour](#-dashboard-tour) · [Insights](#-key-insights) · [Recommendations](#-recommendations) · [How It Was Built](#-how-it-was-built) · [Repo Structure](#-repo-structure)

</div>

---

## 🎯 The Big Picture

A call center lives or dies on three questions:

| ❓ Question | 📊 Metric |
|---|---|
| Do we **pick up**? | Answer Rate · Speed of Answer |
| Do we **solve** the problem? | Resolution Rate · Talk Time |
| Are customers **happy**? | Satisfaction Rating |

This dashboard answers all three, then lets you slice by **month, topic, and agent** to find where the gaps are.

<div align="center">
<img src="images/kpi_strip.svg" alt="KPI snapshot" width="100%"/>
</div>

---

## 🖼️ Dashboard Tour

<table>
<tr>
<td width="50%" align="center">
<b>🏠 HomePage</b><br/>
<sub>Navigation hub with a card for every section</sub><br/><br/>
<img src="screenshots/homepage.png" alt="HomePage"/>
</td>
<td width="50%" align="center">
<b>📈 Overview</b><br/>
<sub>Executive summary and key metrics</sub><br/><br/>
<img src="screenshots/overview.png" alt="Overview"/>
</td>
</tr>
<tr>
<td width="50%" align="center">
<b>🧑‍💼 Agents</b><br/>
<sub>Individual performance and resolution</sub><br/><br/>
<img src="screenshots/agents.png" alt="Agents"/>
</td>
<td width="50%" align="center">
<b>☎️ Calls</b><br/>
<sub>Call logs, speed, and trends</sub><br/><br/>
<img src="screenshots/calls.png" alt="Calls"/>
</td>
</tr>
</table>

**Interactive features:** slicers for Month, Topic, and Agent that filter every chart · a one-click **Clear Filters** macro · dynamic chart titles that rewrite themselves as filters change · page-to-page navigation buttons.

---

## 🧩 Questions the Dashboard Answers

<details open>
<summary><b>🧑‍💼 Agents page</b></summary>

- Who answered the most calls, and at what answer rate?
- Who resolved the most calls, and at what resolution rate?
- Who answers fastest?
- How long does each agent take to resolve a problem, and does speed cost satisfaction?
- Which topics are hardest to resolve?

</details>

<details open>
<summary><b>☎️ Calls page</b></summary>

- Which topic is most frequent in each month?
- How long do resolved calls last versus answered-but-unresolved calls?
- How many calls were resolved, answered but not resolved, or never answered?
- On which days do unanswered calls happen most?

</details>

---

## 💡 Key Insights

### 1. 📵 About 1 in 5 calls is never answered
**946 of 5,000 calls (19%)** went unanswered, a steady **18–20% abandonment rate every day of the week**. Saturday has the most (154) and Tuesday the fewest (121), but the *rate* barely moves, so this is a staffing-level issue, not a bad-day issue.

### 2. ⏱️ Answer speed is slow across the whole team
Average speed of answer is **67.5 seconds**. Every agent falls between roughly **64 and 72 seconds**. (Against a common industry benchmark of 20 seconds, no agent comes close.)

### 3. ✅ Once answered, most problems get solved
Of the **4,054 answered calls**, **3,646 (90%) were resolved** and 408 were not.

### 4. 🤝 Agents perform within a narrow band
| Metric | Range across agents |
|---|---|
| Calls answered | 477 to 536 |
| Answer rate | ~78% to 83% |
| Resolution rate | ~87% to 91% |
| Satisfaction | 3.3 to 3.5 |

The gap between best and worst is small, so **improvement opportunities are team-wide, not about individual agents.**

### 5. 🧾 Unresolved calls are *not* longer, except one topic
Unresolved calls usually run **~3.5 min vs ~3.8 min** for resolved ones. The exception is **Contract related: 4.1 min unresolved**, which suggests agents struggle with contract questions and spend extra time without a fix.

### 6. 📦 Demand is evenly spread
Each topic receives **313 to 382 calls per month**, with no topic dominating in any month.

---

## 🛠️ Recommendations

| Priority | Action | Why |
|:--:|---|---|
| 🔴 | Add capacity or schedule more staff to cut the 19% unanswered rate | Largest, steadiest source of lost customers |
| 🔴 | Set a speed-of-answer target and track it | Current ~67 s is far above typical benchmarks |
| 🟠 | Train agents on **Contract related** issues | Only topic where unresolved calls run long |
| 🟡 | Share best practices across agents | Performance is tightly clustered, so team-wide coaching pays off |
| 🟡 | Revisit satisfaction drivers | 3.4 / 5 is flat across agents, so the cause is likely process, not people |

---

## ⚙️ How It Was Built

```mermaid
flowchart LR
    A[📄 Raw Call Data<br/>5,000 rows] --> B[🔧 Power Query<br/>clean & transform]
    B --> C[🗄️ Data Model<br/>Power Pivot]
    C --> D[🧮 DAX Measures]
    D --> E[📊 PivotTables<br/>+ PivotCharts]
    E --> F[🖥️ Interactive Dashboard<br/>Slicers + VBA]
```

### Dataset fields
`Call Id` · `Agent` · `Date` · `Time` · `Topic` · `Answered (Y/N)` · `Resolved` · `Speed of answer in seconds` · `AvgTalkDuration` · `Satisfaction rating`

### Data prep with Power Query
`AvgTalkDuration` arrived as a time-only value stored as a datetime. It was converted to numeric seconds and minutes:

```m
Time.Hour([AvgTalkDuration]) * 3600 +
Time.Minute([AvgTalkDuration]) * 60 +
Time.Second([AvgTalkDuration])
```

### Sample DAX measures
```dax
Answer Rate     = DIVIDE([Answered Calls], [Total Calls])
Resolution Rate = DIVIDE([Resolved Calls], [Answered Calls])

Answered Not Resolved =
CALCULATE([Total Calls],
    'Fact Calls'[Answered (Y/N)] = "Y",
    'Fact Calls'[Resolved] = "N")

Avg Talk Resolved (min) =
CALCULATE(AVERAGE('Fact Calls'[Talk Min]),
    'Fact Calls'[Answered (Y/N)] = "Y",
    'Fact Calls'[Resolved] = "Y")
```

> **Design decision:** Resolution Rate is divided by *answered* calls, not total calls, because a call nobody picked up can never be resolved.

### Clear Filters macro (VBA)
```vba
Sub ClearFilters()
    Dim sc As SlicerCache
    For Each sc In ThisWorkbook.SlicerCaches
        sc.ClearManualFilter
    Next sc
End Sub
```

### Design principles applied
- 🎨 One consistent palette across all four pages
- 📏 Every chart axis starts at **zero**, so differences are never exaggerated
- 🗣️ Chart titles state the **finding**, not just the field names
- 🧭 Week starts on **Saturday** to match the local calendar

---

## 📁 Repo Structure

```
PwC-Call-Center-Dashboard/
├── 01 Call-Center-Dataset
├── PwC_Call_Center_Dashboard.xlsm   # the dashboard
├── images/
│   ├── call_center_banner.png
│   └── kpi_strip.svg
├── screenshots/
│   ├── homepage.png
│   ├── overview.png
│   ├── agents.png
│   └── calls.png
└── README.md
```

## ▶️ How to Use

1. Download `PwC_Call_Center_Dashboard.xlsm` and open it in **desktop Excel** (macros and the Data Model need it).
2. Click **Enable Content** when prompted so the Clear Filters button works.
3. Start on **HomePage** and use the navigation buttons.
4. Use the Month, Topic, and Agent slicers; press the 🔻 icon to reset.

---

<div align="center">

**Built by Eman** · [GitHub @Emanorabi254](https://github.com/Emanorabi254)

*Excel · Power Query · Power Pivot · DAX · VBA*

</div>
