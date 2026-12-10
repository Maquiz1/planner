# Your Life Planner: how to set it up

This takes about 5 minutes, once, on a computer. After that, the planner works in Google Sheets on your computer, tablet and phone.

## 1. Build the planner (computer, one time)

1. Open **sheets.new** in your browser. This creates a new, empty Google Sheet.
2. In the menu, click **Extensions ▸ Apps Script**. A new tab opens.
3. Delete the few lines already there. Open this link: https://raw.githubusercontent.com/Maquiz1/planner/main/Code.gs
   Select everything (Ctrl+A, or ⌘+A on a Mac), copy it, and paste it into the Apps Script box. Then click the **Save** icon (💾).
4. In the toolbar, look at the box next to **▶ Run**. It must say **setup** (if it says *onOpen*, click it and choose **setup**). Then click **▶ Run**. You don't need the blue **Deploy** button.
5. Google asks for permission the first time. Click **Review permissions** and choose your account.
   - A warning says **"Google hasn't verified this app"**. This is normal for a personal script. Click **Go to … (unsafe)** (you may need to click **Advanced** first).
   - On the next screen, tick **Select all**, then click **Continue**. The planner can only use this one spreadsheet, and the second permission is for its pop-up messages and menu.
6. Wait 2–4 minutes. If a message says *"Run setup again to finish"*, click **▶ Run** once more and it picks up where it stopped.
7. Go back to the spreadsheet tab and **reload the page**. The file is now called *Life Planner 2027* and has a **Planner** menu.

## 2. Make it yours

Open the **Start Here** tab and fill in your first name and the day your week starts. The year is already set to **2027** and the currency to **TShs**.
If you change the currency, choose **Planner ▸ Apply currency from Start Here**.

The planner comes with a few example entries so you can see how everything connects. When you're ready, choose **Planner ▸ Clear example data**.

## 3. How to use it day to day

| You want to… | Go to… |
|---|---|
| See everything at a glance | **Dashboard** |
| Add a to-do (with a date and time) | **Tasks**: it appears on Day, Week, Month, Calendar and Dashboard |
| Add a birthday, appointment or deadline | **Dates**: tick *Every year* for birthdays |
| Plan your day hour by hour | **Day** |
| Tick off habits | **Habits Jan … Habits Dec** |
| Log spending or income | **Transactions** |
| Set your monthly budget | **Budget** (scroll down to *Budget plan*) |
| Log sleep, water, exercise, mood | **Wellness** (use *Jump to today*) |
| Write gratitude and reflections | **Journal** |

White cells are for typing. Light-grey cells calculate themselves; Google Sheets warns you before you type over one.

## 4. Phone and tablet

Install the free **Google Sheets** app and open the file from it. Checkboxes, dropdowns, charts and all the calculations work there.
Use the tab bar at the bottom to move between sections. The **Planner** menu (currency, resets) appears only on a computer.
