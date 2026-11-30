# Selections Warehouse — Help Manual

*How warehouse staff check in deliveries, keep track of the bays at Stokley, load the truck for site, and deal with problems, using the Warehouse screen on the tablet. Written for people, not programmers.*

*November 2026 edition*

## Part I — Getting started

What the screen is, and how to get around it.

### What the Warehouse screen is for

The Warehouse screen shows every selection the team has ordered for the active jobs, and lets you record what happens to it once it reaches the warehouse: when it arrived, what shape it was in, which bay it's in, and when it went to site.

Everything you record is saved straight to SharePoint, the same place the other Selections screens read from. Your LC sees what you check in, what you flag and what you set aside.

> **You need a connection.** Nothing is saved on the tablet. If a save fails, the screen tells you ("Didn't save. Check the connection and try again.") and puts things back the way they were, so try again once you have signal.

### Signing in

Open the screen and click **Sign in** with your Bellweather Microsoft account. You stay signed in on that tablet after that.

The top bar shows your name, the version number, and a dot. A **green dot** with "SharePoint" next to it means you're connected. If the screen says **Can't reach SharePoint**, reload the page.

The screen loads one job at a time, so on a busy day the lists fill in over a few seconds.

### Finding your way around

Down the left side (or along the bottom, on a tablet held upright or a phone) are five buttons:

- **Check in**: deliveries on order. The number is how many items are waiting to arrive.
- **Bays**: a map of the bays at Stokley and what's in each one.
- **Pull for site**: a picking list for loading the truck for one job.
- **Returns & flags**: anything with a problem. A red number means something needs looking at.
- **Tools & supplies**: shop tools and supplies kept in the bays. A red number means supplies are running low.

**Opened from an office screen:** when someone on Sales, Design or LC opens a project here from their view menu, the screen starts on that job and the top bar has a button back to their view (for example **← LC View**). It stays for that browser tab, even after a reload. Opened directly, there is no Back button.

Along the top are the **job buttons**. Tap a job to see only that job, or **All jobs** to see everything. Jobs show by project name, each with its own colour dot; the same colour marks that job's items everywhere on the screen.

The **search box** at the top right finds items by name, vendor, room or bay. Type at least three characters of a model number to find an item by the number on the box (this works when the designer wrote the model number in the selection's description). The search box is hidden on the Bays page.

Tapping most things opens a **side panel** on the right (on a smaller screen, a sheet that slides up from the bottom). Close it with the **×** in its corner, or the Esc key on a keyboard.

> **Light / dark** at the bottom of the left-hand buttons switches the screen between light and dark. It's not shown when the buttons are along the bottom.

### Undo

After most changes, a message appears at the bottom of the screen with an **Undo** button for about five seconds. Tap it to put things back exactly as they were before. If some items didn't save, the message says how many.

## Part II — Check in a delivery

Recording what arrived, and where you put it.

### What's on the Check in page

**Check in** lists everything that has been ordered but hasn't arrived yet, grouped into deliveries: one card per vendor, per job, per order date. Each card shows the vendor, the job, how many items, when it was ordered and the first few items.

On the right of each card is when it's due:

- **Due** and a date: when it should arrive.
- **Due today**.
- **Overdue** in red, with how many days late.
- **No order date**: nobody has recorded when it was ordered.

The due date is the order date plus the lead time on the selection. If no lead time was recorded, the screen assumes two weeks. The soonest-due deliveries are at the top.

Items the client is supplying themselves don't appear here.

### Checking in a delivery

1. Tap the delivery that just arrived. The panel opens with every item on that order ticked.
2. **Untick anything that didn't come.** It stays on the Check in list for next time.
3. For each item that came, pick its condition: **OK**, **Damaged**, **Wrong item** or **Short**. If it's not OK, a box appears: say what's wrong (for example, "1 of 8 boxes cracked").
4. Under **Where is it going?**, tap the bay you're putting it in. See the next section.
5. Check **Date received** (today, unless you change it) and **Received by** (your name, unless you change it).
6. Tap **Check in** (the button says how many items). It stays greyed out until at least one item is ticked and you've picked a bay.

The delivery leaves the Check in list. Anything you marked Damaged, Wrong item or Short goes onto **Returns & flags** and the message says "flagged for your LC".

> **If the paperwork doesn't match the screen,** check in what you can see and untick the rest. Don't tick something that isn't there.

### Picking a bay

The bay picker shows the bays at Stokley in rows (A, B, C…) and numbers. It shows:

- a **grey** bay already has something in it;
- a bay **outlined in the job's colour**, with a small dot, already has things for this job. A line underneath says which bays those are, so you can keep a job's items together.

Tap a bay to choose it; tap it again to clear it. Two more buttons sit under the bays:

- **Straight to site**: it didn't come into the warehouse; it went to the job.
- **Stokley, bay later**: it's at Stokley but you haven't put it in a bay yet. It shows up on the Bays page under "No bay noted" until someone gives it one.

### Something arrived that isn't on the list

Use this when a box turns up that you can't match to any delivery on the screen.

1. On **Check in**, tap **Something arrived that isn't on the list** (the dashed card under the deliveries).
2. Under **What is it?**, describe it. Include any model number on the box.
3. Under **Name, PO or address on the label**, copy what the label says. This is optional, but it's what helps your LC work out whose it is.
4. Pick where you put it.
5. Check **Your name** and tap **Set it aside**.

It goes on **Returns & flags** under "Arrived, not on the list", and shows in its bay on the Bays page, until someone matches it to a job (see Part V).

## Part III — Bays

Seeing what's where, moving things, and checking a bay.

### The bay map

**Bays** shows Stokley as a grid. Each bay shows its name, how many items are in it, and which jobs they belong to (with the job's colour and a count). Empty bays are dashed. A bay with a **red outline** has something in it that is flagged, or that wasn't found the last time the bay was checked.

Under the map is a key of which jobs are in the warehouse and how many items each has.

Pick a job at the top to see only that job's items. Things that arrived and aren't on the list only show when **All jobs** is selected.

### Looking in a bay

Tap a bay to see everything in it: each item with its job, product and any problem. Things set aside that aren't on the list show in grey. Once every item in the bay has been audited (below), the panel shows the time of the audit.

### Moving something

Tap **Move** next to an item, then tap the bay you've moved it to (or **Straight to site** if it's gone to the job). It saves as soon as you tap. **Cancel** backs out without moving it.

### Items with no bay

If anything was checked in as "Stokley" without a bay, a section called **No bay noted** appears under the bay map. Tap **Set bay** next to each one and pick its bay.

### Auditing a bay

An audit is a quick check that what the screen says is in a bay really is.

1. Tap the bay, then **Audit this bay**.
2. Tick each item you can see on the shelf.
3. If you find something there that isn't on the list, tap **+ Something here that isn't listed**. It opens the "not on the list" form with that bay already picked.
4. Tap **Finish audit**. The button shows how many you've ticked out of how many there should be.

Anything you didn't tick is flagged as missing. It appears under **Not found in a bay audit** on the Bays page and on **Returns & flags**, and its bay gets a red outline. **Cancel** stops the audit without saving anything.

## Part IV — Pull for site

Loading the truck for one job.

### Making a pull list

1. Tap **Pull for site**. It always shows one job at a time; tap the job you're loading for.
2. The list shows everything for that job that is in the warehouse, grouped by bay in order, so you can walk the aisles.
3. If the job's items fall into more than one category, buttons at the top let you narrow the list (for example, just plumbing). **Everything** shows the lot.

Each item shows its room and product. An item that was flagged when it arrived shows a red line, for example "Damaged – check with your LC first". Check before you load it.

### Ticking items onto the truck

Tick each item as it goes on the truck. It turns green, is crossed out and says **On the truck**, and its location changes to on site. The bar at the bottom counts how many are loaded.

Untick an item if it came back off the truck. It goes back to the bay it was pulled from.

- **Mark all loaded** ticks everything still waiting on the list you're looking at (only the category you picked, if you picked one).
- **Copy list** copies the pull list as text, with a tick box, the item and its bay for each line, so you can paste it into a text or email. Some devices don't allow copying; the screen tells you if so.

> Items loaded earlier stay on the pull list, ticked, so you can see the whole job's load in one place.

## Part V — Returns & flags

Everything that needs a decision. Pick a job at the top to see just that job.

### Flagged on arrival

Items checked in as **Damaged**, **Wrong item** or **Short**. Each shows what was wrong.

- **Sorted**: the problem is dealt with and you're keeping it. The flag clears.
- **Send it back**: it's going back to the vendor. It moves to "To return to the vendor".

### To return to the vendor

Items waiting to go back, with the vendor's name and the reason.

- **Gone back**: it has left the warehouse to go back to the vendor. It drops off the screen.
- **Keep it**: you've decided to keep it after all. The return and the flag both clear.

### Not found in a bay audit

Items that weren't on the shelf when their bay was audited.

- **Found it**: it turned up where it should be. The flag clears.
- **It's somewhere else**: it turned up in a different bay. Pick where it is now, the same as moving it.

### Arrived, not on the list

Things set aside with **Something arrived that isn't on the list**. They only show when **All jobs** is selected.

1. Tap **Match to a job**.
2. Tap the job it belongs to. The panel lists that job's items that haven't arrived yet.
3. Tap the item it is. That item is checked in, with the bay, date and name from when it was set aside, and the unlisted entry clears.

If it doesn't belong to any job, or has been dealt with some other way, tap **Not ours / dealt with** to clear it.

## Part VI — Tools & supplies

The shop's own tools and supplies kept in the bays. These aren't tied to any client selection.

### Tools

Tap **Tools** at the top. Tools that are out are listed first under **Out right now**, with who has them; the rest are grouped by type (power tools, hand tools, ladders and so on) with the bay they live in.

- **Take it**: pick the job it's going to, or type a person's name, then tap **Take it**.
- **Bring it back**: it's back in the shop.

### Supplies

Tap **Supplies** at the top. Each shows how many are left and where they're kept. Supplies at or below their "low at" number are listed first under **Running low**.

- **Used one** takes one off the count.
- **+ Restock** adds one to the count.

### Adding a tool or supply

1. Tap **+ Add a tool** (or **+ Add a supply**).
2. Give it a **Name** and pick its **Type**.
3. For a supply, enter **How many**, the **Unit** (bags, boxes…) and, if you want a warning, **Low at**: the count at which it shows as running low.
4. Under **Lives in**, pick its bay.
5. Tap **Add**.

> Tools and supplies changes don't have an Undo button. If you tap the wrong one, tap the opposite button (for example, **+ Restock** after an accidental **Used one**).
