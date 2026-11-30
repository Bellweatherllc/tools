# Selections LC — Help Manual

*How logistics coordinators use the LC screen: your projects, ordering, receiving, pulling for site, returns, costs and the trade kit. Written for people, not programmers.*

*November 2026 edition*

## Part I — Getting around

The LC screen is built for a laptop. Everything on it is saved to SharePoint as you go, so the rest of the team sees your changes on their screens too.

### Signing in

Open the LC screen and sign in with your Bellweather Microsoft account. You only need to do this once per browser.

The top bar shows your name, the version number, and a dot. A **green dot** next to **SharePoint** means you're connected and your changes are being saved. If the dot is grey and it says **Not connected**, reload the page.

**Help** in the top bar opens this manual in a new tab.

### Choosing a project

Sales, Design and LC choose projects the same way.

- **The title is a menu.** Click it (for example **My projects** with the arrow) to pick a list:
  - **All projects**: every project active on the Pipeline, plus every job that already has selections.
  - **My projects**: every project whose team in Projects Manager names you, in any role (Sales, Designer, Designer 2, PM, LC 1, LC 2). You don't build it; when someone puts you on a team there, the project shows up here. If you're on no team, the screen opens on All projects.
  - **Each person's projects** (for example "Sam's projects"), under **People**. This screen's role comes first; the others are under **Other people**.
  - **Lists**: your own under **My lists**, other people's under **Everyone's lists**.
- **Keys:** **M** for My projects, **A** for All projects (when you're not typing in a box).
- **Make a list:** title menu, **+ New list**, give it a name, then star the projects that belong in it and click **Done**. **Edit** (beside the title) stars or unstars projects later, **Rename**s it or **Delete list** (click twice). Only the owner can change a list. On someone else's list, **Copy to my lists** makes your own copy. Lists are shared by Sales, Design and LC: a list made on one screen is on the other two.
- **Switch project:** on a project, click its name. Your current list comes first, then every other project. Type to search by name, address or anyone on the team. Each project says your role on it ("You: Designer").
- **The view menu** beside the title shows the view you're on (for example **LC View**), in the same lettering as the top bar. Pick **Sales View**, **Design View** or **LC View** to see the same project, or the same list, there. Your department's view is marked. Under **On site**, **Warehouse View** and **Field Mechanic View** open the project as the warehouse or a field mechanic sees it, live; they have no view menu, only a **← LC View** (or Sales, or Design) button in the top bar to come back. The button stays for that browser tab, even after a reload.
- The screen remembers your list in this browser.

### The home page

From top to bottom, the home page shows the list you picked (it opens on **My projects**):

- **Coming up** — timeline stages starting in the next two weeks across the list's projects (Today, Tomorrow, then dates). Click one to open that project.
- **Needs attention** — a short list of things to deal with. Click the heading to open or close it. See *Needs attention* below.
- **Project cards** — one card per project, soonest next stage first. Each card shows a ring marked **in hand**: the share of the project's items that are received, on site, owner or electrician supplied, or installed (returned and replaced items are left out). Ordered items that haven't arrived don't count yet. Point at the ring to see the counts. The card also shows the next stage and its date, and how many items are on order and still to order. Click a card to open the project. **All projects** shows a plain list instead, with archived projects under **Show archived**.

Under each card are three small icons: the **Plans folder**, the **Map**, and the **Matterport** scan. A solid icon opens the link. A faded icon means the link is missing; see *Project links* in Part VI.

> **A project with no selections yet** still shows up if it's active on the Pipeline. Its card says "No selections yet" until its selections are loaded from Buildertrend.

### Opening a project

Click a project card to open it. Across the top are the project's pages: **Overview**, **Receive**, **Pull for site** and **Trade kit**. The button at the far left (for example **← My projects**) takes you back to the home page. Click the project's name to switch project.

### Needs attention

Needs attention collects items from the projects in your current view, worst first. The tabs across the top filter it:

- **Damaged** — something arrived damaged, wrong or short and hasn't been resolved.
- **To return** — an item waiting to go back to the vendor, or an order waiting to be cancelled.
- **Late or rough-in** — ordered 14 or more days ago and still not in; past or within a week of its order-by date; still on order with its stage a week or less away; or a rough-in item not yet selected or ordered.
- **Long lead** — not ordered yet and its lead time is given in weeks or months.

It shows five at a time; click **Show all** for the rest. Click any row to open that item.

## Part II — A project's Overview

The Overview is the full list of a project's selections and building materials.

### The project summary

At the top is a summary box for the project:

- Client, address (click it to open Maps once the project's location is known), and links to the Plans folder and Matterport.
- **Project team**, if names are filled in.
- **The timeline** — the project's stages with their dates. See Part V.
- **The counts** — received or on site, ordered but not in, not ordered yet, not selected yet, and how many are waiting to be returned or cancelled.
- **The money** — see *Costs and allowances* below.

Click the project name in the summary box to edit its details: name, address, client, neighborhood, plans and Matterport links, and the project team.

### The item list

Each row shows the install location (the room), the item, its finish, SKU and quantity, the type and vendor, whether it's a **Selection** or a **Building material**, where it is now, and a status tag.

The status tags:

| Tag | Means |
|---|---|
| Not selected | Nobody has picked this yet (the item starts with "TBD"). |
| Not ordered | Picked, but no order date. |
| Ordered | Has an order date, not in yet. |
| *Bay name, e.g. Stokley, D3* | Received and stored there. |
| On site | Pulled from the warehouse and taken to the job. |
| Installed ✓ | Marked installed. |
| Owner supplied / Electrician supplied | Someone else is providing it. |
| Return / Cancel order | Waiting to go back or be cancelled. |
| Returned | Gone back; shown crossed out. |
| Damaged, Wrong item, Short | Flagged when it arrived. |

Some tags are buttons. Click **Not ordered ▾** to mark the item ordered. Click a bay name or **On site ▾** to move the item somewhere else.

Click a room name to show only that room's items. Click the **×** on the "Showing…" chip to see everything again.

### Search, sort and filter

- **Search** finds items by name, SKU, vendor, room, type, finish, or the order number on a receipt.
- **Sort** groups the list by **Category**, **Install location**, **Current location**, or **Timeline** (the stage each item is needed for, with its order-by date).
- **Show** narrows the list: Selections only, Building materials, Not selected, Not ordered, Ordered, Received, Installed, To return, or Returned.

Click a section heading to fold it away; the screen remembers which sections you folded. **More ▾ → Collapse all sections** folds or opens them all at once.

> **Rough-in items sit at the top** of the Category sort, because they have to arrive before the walls close.

### Costs and allowances

The summary box shows the money twice: once for **Selections** and once for **Building materials**. Each has:

- **Price** — the total price of the items.
- **Allowances** — the allowance total, when there are allowances.
- **Over allowance** or **Under allowance** — the difference, in red when it's over.
- **Actual cost so far** — the actual costs entered on items.

To enter an item's cost, open the item and click **Price each**, **Allowance** or **Actual cost** under **Ordering & cost**. When you enter a price each, the total is worked out from the quantity. The allowance belongs to the whole Buildertrend selection, not to one line.

### Working on many items at once

Choose **More ▾ → Select items**, then click rows to select them. A bar appears at the bottom with:

- **Set current location** — moves them all to one bay, or Onsite. Items that weren't checked in yet are marked received today.
- **Set install location** — gives them all the same room.
- **More ▴** — Mark ordered today, Mark installed, Owner supplied, Electrician supplied, Track as building material, Track as selection.

Click **Done selecting** when you're finished. Most of these can be undone right after with **Undo**.

### Adding an item

Click **+ Add item** for anything you need to order and track that isn't in the selections: extras, out-of-scope items, or things nobody picked. Fill in the item, room, section, type, finish, vendor, SKU, quantity, price each, allowance and product link.

Start typing the item name and pick one used on another project: the vendor, SKU, type, finish and link fill in from that one. **Not in scope / not a selection** is ticked to start with; untick it if the item is a real selection.

### Exporting to Excel

**More ▾ → Export to Excel** downloads the project as a spreadsheet: one row per item, with its status, vendor, SKU, prices, allowance, actual cost, dates, locations and notes, plus a **Job info** sheet with the address and project team.

## Part III — An item, step by step

Click any item to open its details on the right.

### What the item panel shows

- The item's room, name, finish and SKU, and its status. Not-ordered items show their **order by** date (in red when it's a week or less away).
- **One main button** for the next step: **Mark ordered**, **Check in**, or **Mark installed**.
- **More actions ▾** for everything else (listed below).
- **Product**, **Ordering & cost** and **Where it is** — the item's details. **Click any field to change it**, then press Enter or click away to save. Press Esc to cancel.
- **What was chosen** — the full Buildertrend description of the choice.
- **Cost line items** — the Buildertrend cost lines.
- **Discussion** — comments posted on the selection.
- **Files** — pictures, manuals, cut sheets and quotes. See *Pictures and manuals* below.
- **Notes**, **In this set** (items that go together), and **History** (who checked it in, pulled it and installed it, and when).

> **Your changes stick.** Fields you change here are kept the next time selections are re-imported from Buildertrend.

### Marking an item ordered

Click **Mark ordered** (or the **Not ordered ▾** tag in the list). Choose **Ordered today**, or pick the date it was ordered and click **Save date**. Undo is offered right after.

If it was marked ordered by mistake, open **More actions ▾ → Mark not ordered**. This also clears any check-in.

### Owner supplied and electrician supplied

For an item nobody at Bellweather needs to order, open **More actions ▾** and choose **Owner supplied** or **Electrician supplied**. Either one counts as "in" for the project's progress. The same menu turns them off again.

### Selection or building material

Each item is tracked as either a **Selection** or a **Building material**. The screen guesses from the category and type. To change it, open **More actions ▾ → Track as building material** (or **Track as a selection**). This decides which money total the item counts toward and which **Show** filter it appears under.

### Items that go together

**Goes with** (under Notes) links an item to another one, for example a valve and its trim. Linked items show "Set of…" in the list and **In this set** on the panel. When you pull one for site, the screen warns you if the rest of its set isn't selected, ordered, in, or stored in the same bay.

### Changing a selection

If the client switches to a different product, open **More actions ▾ → Change selection**. Enter the new item, finish, vendor, SKU, quantity, price and the reason. The new item is added and the old one is crossed out:

- If the old one hadn't been ordered, it's simply replaced.
- If it was already ordered, it goes on the list to **cancel**.
- If it was already in, it goes on the list to **return**.

### Duplicating or deleting an item

- **Duplicate item** makes a copy for another room, with a new quantity. Ordering and receiving start fresh on the copy.
- **Delete item** asks you to click twice. Undo is offered right after.

### Pictures and manuals

Add pictures, manuals and other files in the item's **Files** section:

1. Drop files on the box, or click **choose files**.
2. Check the **kind** of each file: Image, Manual, Cut sheet, Quote or Other. The screen guesses from the file name.
3. Click **Add 1 file** (or **Add 3 files**, etc.).

Files go into the project's folder in the SharePoint files library and are tagged to the item, so every screen finds them. Files can be up to 250 MB. If a name is already taken, the new file is renamed; nothing is ever overwritten or deleted. A file that didn't upload stays in the list so you can try again.

> **Quotes stay in the office.** Files marked **Quote** are never shown on the Field screen, because they carry prices. When in doubt, the screen marks a price document as a Quote.

Manuals and cut sheets added here are the ones the **Trade kit** lists for each item.

## Part IV — Receiving, pulling and returns

### Receive: checking in a delivery

The **Receive** page lists everything ordered that hasn't arrived yet, grouped by order (or by vendor and order date), soonest expected first. The expected date is the order date plus the item's lead time, or two weeks if there's no lead time. Late orders say **Overdue by…**.

**Showing** at the top chooses between every project in your current view (one box per project) or a single project.

To check in an item, click **Check in** and fill in:

- **Date received** — today to start with.
- **Where it's stored** — the bay at the warehouse, for example D3, or **Onsite**. Typing just "D3" is saved as "Stokley, D3". Recent bays are offered as buttons.
- **Condition** — OK, Damaged, Wrong item or Short. Anything but OK needs a note saying what's wrong.
- **Notes for the team** — optional.

When several items came in the same delivery, click **Check in all** on the order, untick anything that didn't come, and set one date and bay for the rest. Use this only when everything arrived OK; check in a damaged item on its own.

**Recently checked in** at the bottom lists the last ten, with an **Undo** button on each.

### Moving an item, and marking it installed

- To move a received item to another bay, click its bay tag in the list, or set its **Current location** on the item panel.
- An item that went to site and came back: **More actions ▾ → Back to warehouse**, then enter the bay and, if you like, why it came back.
- When it's in the house, click **Mark installed** (**Not installed yet** in More actions undoes it).

### Returns and flags

The **Returns & flags** tab on the Receive page has two lists:

- **Flagged on arrival** — deliveries checked in as damaged, wrong or short. Follow up with the vendor, then click **Mark resolved**, or **Send it back** to put it on the return list.
- **To return or cancel** — items going back and orders to cancel. Once it's done, click **Mark returned** (or **Mark cancelled**), enter the date and any RMA number or credit, and it drops off the list. **Keep it instead** takes it off the list without returning it.

To start a return or cancellation from an item, open **More actions ▾ → Return item** (or **Cancel order** if it hasn't arrived). Pick a reason (Damaged, Wrong item, Extra / over-ordered, Selection changed, Other) and add a note. The item comes off the pull list.

**Recently returned or cancelled** shows the last ten that were finished.

### Pull for site

**Pull for site** lists what's waiting at the warehouse, grouped by bay, so you can load the truck.

By default it shows every project in your current view, one box each. **For** chooses **Everything**, or **Each project's next stage**. Tick an item as it goes on the truck; it's then marked **On site**. Untick it to put it back on the shelf. Items stay on the list for 12 hours after they're ticked, so you can see what went.

Items flagged on arrival carry a warning to check before taking them.

### Pull lists for one project

Click **Open pull for…** on a project's box (or pick the project under **Showing**) for the full single-project page. **For** lists the project's stages, with how many received items each has, starting on the next stage.

1. Click **Start a pull list**.
2. Click **+ Add** on each item that should go.
3. Use the **Pull list ▾** menu: **Mark all loaded** when it's on the truck, **Copy list to text** to paste into a text to the field mechanic, or **Download trip sheet** for a spreadsheet.
4. Click **Finish pull list** to save it under **Past pull lists**. **Cancel** throws the list away (Undo is offered).

**Pull history** at the bottom lists everything that's gone out to the project, by day, with who pulled it.

## Part V — The timeline

### Stage dates

Each project has a timeline of stages: Demo, Rough-in, Insulation/Drywall, Tile, Cabinets & Counters, Trim & Paint, Fixtures & Install, and Punch. The timeline is in the project's summary box on the Overview. Past stages are marked, and the next one is highlighted.

Click a stage to set or clear its start date. The dates feed **Coming up** on the home page and the next stage on each project card.

### Order-by dates

Every item is needed for a stage. The screen works this out from the item's category, and you can change it with **Needed for** under *Where it is* on the item panel.

An item's **order by** date is its stage's start date, minus its lead time (two weeks if none is given), minus one more week of cushion. Items within a week of their order-by date, or past it, show up in **Needs attention**. Sort the Overview by **Timeline** to see items grouped by stage with their order-by dates.

### Editing the schedule

Click **Edit schedule** above the timeline to:

- **Untick** any stage this project doesn't have. Items for a skipped stage move to the nearest stage still on the schedule.
- **Set several dates at once.**
- **+ Add a stage** — give it a name, a date, and the stage it comes after. Click the **×** next to a custom stage to remove it.

Click **Save schedule** to keep the changes. Undo is offered right after.

## Part VI — Trade kit and project links

### The trade kit

**Trade kit** gathers what each trade needs for the project. Pick a trade from the buttons at the top (Plumbing, Electrical, HVAC, Appliances, Tile & Flooring, Doors & Carpentry, Finishes & Millwork, Glass & Mirror, Exterior, Other). Only trades with items on this project appear. Items are sorted into trades by their category.

The four tabs:

- **Takeoff** — every item for the trade: room, item, spec, quantity, status, and whether a manual is on file. **Copy for Excel** copies the table to paste into a spreadsheet.
- **Manuals** — the manuals and cut sheets on file for each item, and a list of items with none yet. To add one, open the item and drop the PDF on its **Files** box, marked as Manual or Cut sheet.
- **Rough-in** — for Plumbing, Electrical, HVAC and Appliances only. Type rough-in notes for each item, room by room (heights, offsets, connections, boxes); each note saves when you click away. **Copy rough-in sheet** copies them all as text for the trade.
- **Share** — who does this trade on the project, and what they've been sent (below).

### Sharing with a trade

On the **Share** tab:

1. Pick who does the trade on this project. If they're not listed, choose **+ Add someone to the directory…** and enter their name, company, email, phone and trades.
2. Tick what to send: Takeoff, Manuals & cut sheets, Rough-in sheet.
3. Click **Copy message** and paste it into an email or text to the trade.
4. Click **Mark as sent** to log it. The **Sent** list shows who got what, and when.

> **Manual links only open for staff.** The message lists the items and file names; the trade can't yet open the files without a Bellweather sign-in. A share link the trade can open is planned, as are marked-up rough-in drawings.

### The trade directory

The trade directory is one shared list of trade contacts, used by every project and every LC. Pick a contact on one project and they're available on all of them. **Edit contact** changes them everywhere; the screen tells you which other projects use them.

### Project links: plans, map and Matterport

The Plans folder, Map and Matterport links come from the project's record on the Pipeline. When one is missing, its icon on the project card is faded. Click it to see why and what you can do:

- **Plans folder** — found automatically in the project's SharePoint folder. If the project has no folder linked, link it with the Doc Linker on the Pipeline.
- **Map** — if the address wasn't found, paste a Google Maps link or a "lat, lng" pair and click **Save location**. If there's no address, add it in Projects Manager.
- **Matterport** — click **Browse Matterport folder** to find it, then paste the link and click **Save link**.

What you save here goes onto the project on the Pipeline, marked as set by hand, so every screen uses it and the automatic check won't replace it.

> **"Isn't matched to a project on the Pipeline"** means the project's Job Code on the Pipeline doesn't match the name here. Fix the Job Code on the Pipeline.

### Archiving a project

At the top of a project's Overview, **Archive this project** moves it out of the active lists. Everything is still there to look back on; find it under **Show archived** in All Projects. **Move back to active jobs** brings it back.

## Part VII — When something goes wrong

### Messages you might see

- **"Didn't save – try again"** — the change didn't reach SharePoint. Check your connection and do it again.
- **"Can't reach the selections database"** — reload the page.
- **"No selections on this project yet"** — the project is active on the Pipeline, but its selections haven't been loaded from Buildertrend.
- **"No projects list you as LC on the Pipeline"** — your name isn't in LC 1 or LC 2 on any active project. Press **A** to see all projects.
- **"The files library wasn't found"** — the Selections setup hasn't been run. Tell Byron.

### Undo

Most changes show an **Undo** button at the bottom of the screen for a few seconds afterwards: marking ordered or installed, checking in, moving, deleting, returns, schedules and views. Click it to put things back the way they were.
