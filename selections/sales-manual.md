# Selections Sales — Help Manual

*Where every allowance stands on every project, how far each tier is from done, and a record of what each client has been told. Written for people, not programmers.*

*November 2026 edition*

## Part I — Using the Sales screen

Everything a salesperson needs. No setup and no technical steps.

### What the screen is for

Overages used to surface at CA signing. The Sales screen shows them as soon as a designer records a choice, project by project and tier by tier, so the conversation with the client can happen early and be written down.

It only reads selections. Designers make and approve choices on the Design screen; nothing you do here changes a selection.

### Signing in

Open the screen and click **Sign in** with your Bellweather Microsoft account. The browser remembers it: other selections screens, other tabs and the Project Pipeline open without asking again. On a shared computer, sign out of Microsoft when you're done.

### Over/Under, in one line

**Over/Under** is the chosen price less the allowance. BuilderTrend prices include markup, so it is what the client pays.

- **+$1,200** (red) means the choice is $1,200 above its allowance.
- **−$300** (green) means it is $300 below.
- A selection with **no allowance** counts its whole price as above allowance: it is scope the estimate didn't include.
- Selections whose allowance isn't a dollar amount (owner supplied, trade supplied, included) are left out of the money.

### The Projects list

One row per active selections project, named as in the Project Pipeline.

- **Gathered** and **Approved** rings: see below.
- **Allowances**: the total of the project's dollar allowances.
- **Over/Under now**: the total for every approved choice.
- **Possible when approved**: today's Over/Under plus the cheapest and the most expensive option of every selection still open. It is the range the project can still land in.
- **CA signing**: the CA milestone in the Pipeline. "Not set" means the Pipeline has no CA date for the project.
- **Watch**: what needs attention: Over/Under from choices in the last 30 days, choices above allowance the client hasn't been told about, the date of the last choice, open selections with no priced option, and tiers past their due date that aren't closed.

**Sort** by **Soonest CA** (the default) or **Name**. Projects with no CA date go last.

Click a project's row to open it.

### Stars

Click the star beside a project to keep it at the top of the list. Your stars are yours: they are saved to your Microsoft sign-in, so they follow you to any computer, and nobody else sees them.

### The rings

Each set has three rings, one per tier: outer Tier 1, middle Tier 2, inner Tier 3.

- **Gathered** closes when every selection in the tier has at least one option collected.
- **Approved** closes when every selection in the tier has a chosen option with a price. A choice entered at $0 on a dollar allowance doesn't count; it needs a price first.

A ring that stays empty may simply mean the project's selections have no tier yet. Tiers are set by the designers on the Design screen, either on each selection or as category defaults in Project settings. The project page says how many selections have no tier.

### A project's page

From top to bottom:

- **Summary**: Allowances, Chosen so far, Over/Under now, **Client not told** (the total of choices above allowance the client hasn't been told about) and Possible when approved.
- **Rings and tiers**: both ring sets, and for each tier its due date (from the Pipeline), how many selections are gathered and approved, its Over/Under and the allowance still open.
- **By tier**: the same figures as a table, with a total.
- **Room to adjust**: how far below allowance the open selections would need to land, on average, for the project to finish even. If today's Over/Under is already more than all the allowance still open, it says so.
- **Recent choices**: the eight newest approved choices that landed above or below allowance.
- **Selections**: every selection, with its state, allowance, chosen price, Over/Under, when it was chosen and by whom.

### The client link

Under the project name is the project's **client link**: the private address that opens the client's selections without a sign-in. It is the same link the Design screen shows: one link per project, so either screen can make it and both always show the same one.

- **Make a link**: shown when the project has none yet.
- **Copy**: copies the link to paste into an email or text to the client.
- **Open**: opens what the client sees, in a new tab.
- **See on devices**: opens the link in the Device Viewer, inside an iPhone, iPad or laptop. Most clients open links on an iPhone, so check it there first.
- **Turn off** (click it twice): the link stops working. Make a new one here or on the Design screen.

If it says client links aren't set up yet, that is a company-wide setting: tell Byron. More about client links is in the Design manual.

Filter the selections with **Client not told**, **Above allowance**, **Below allowance**, **Not approved** or **No allowance**, and group them by **Tier**, **Room** or **Category**.

### Recording that the client was told

Every approved choice above or below its allowance has a **Client told** box.

1. Tick **Client told** once the client knows. Today's date and your name are recorded.
2. Add a **note** in the box that appears, for example "Discussed at the March meeting, client OK". The note saves when you click or tab away.

Unticking keeps the record of who unticked it and when.

> **This is the written record for CA signing.** Tick it when you have the conversation, not later. The "Client not told" figure on the summary and in Watch shrinks as you go.

If a save fails, the screen says so and undoes the tick, and the top bar reads **Not saved**. Reload and try again.

### Light and dark

**Light / dark** in the top bar switches the colours.

## Part II — Where the numbers come from

For anyone checking a figure. No action needed.

### Data

The screen reads the selections lists on the BWCore SharePoint site (selections, choices, allowances, and each project's design settings) and the Project Pipeline (project names, tier dates and the CA milestone). It keeps nothing in the browser; reload to see the latest.

Stars and "Client told" are saved in the selections design-data list, one row per person for stars and one row per selection for "Client told". The client link is a row in the same list, shared with the Design screen.

### Rules, the same as on the Design screen

- A selection's **tier** is its own tier or the category default from the project's settings.
- **Approved** means a chosen option with a price.
- **Gathered** means at least one option.
- An open selection's range uses its options that have a price; one with no priced option counts as $0 until it gets one.
- Where BuilderTrend selected two items on one selection (a toilet and its seat) and the designer hasn't recorded an approval on the Design screen, the price is the two added together, as in BuilderTrend.
