# Debt Payoff Planner

Desktop planner for payoff dates, extra payments, and interest. Version 2.25.

Your saved plan stays on your computer. It is not included in this repository.

## Install

### Windows

Download and run [DebtPayoffPlannerSetup-2.25.exe](installer/Version%202.x/DebtPayoffPlannerSetup-2.25.exe).

It installs Debt Payoff Planner for Windows and replaces an older copy of this program. Your last saved plan is kept.

### Debian and Ubuntu

```sh
git clone https://github.com/nlaero/DebtPlanner.git
cd DebtPlanner
sh packaging/debian/install.sh
```

Or, without cloning the whole project:

```sh
curl -L -o debt-payoff-planner.deb https://github.com/nlaero/DebtPlanner/raw/main/packaging/debian/debt-payoff-planner_2.25-1_all.deb
sudo apt install ./debt-payoff-planner.deb
```

Start it from the application menu, or run `debt-payoff-planner`. Plans are saved in `~/.config/debt-payoff-planner`.

### Flatpak

```sh
git clone https://github.com/nlaero/DebtPlanner.git
cd DebtPlanner
sh packaging/flatpak/install.sh
```

The first run downloads the Flatpak runtime, so the computer needs a network connection. Debian and Ubuntu also need `flatpak` and `flatpak-builder`:

```sh
sudo apt install flatpak flatpak-builder
```

Start it with `flatpak run io.github.nlaero.DebtPayoffPlanner`.

### From the Python source

Use this when you are changing the program. Python 3.9 or newer is required, plus Tk and CustomTkinter. Excel export also needs openpyxl.

```sh
pip install customtkinter openpyxl
python debt_payoff_app.py
```

On Linux, install Tk as well: `sudo apt install python3-tk python3-pil`.

## How to use

The first time the program opens, choose **View Sample Plan** or **Create New Plan**. The sample is view only. Create your own plan, or use **File → Save As**, when you want to edit.

Help → How to Use shows this same short guide inside the program.

1. **Settings.** Set how often you are paid, the payday your balances belong to, and the extra you can add each payday. Semi-monthly paydays stay on the same two calendar days each month. A short month uses its last day when the later day does not exist. Yearly take-home pay is optional. It feeds the income and debt-to-income figures on Overview. Pay Period Average divides each yearly amount by that line's number of paychecks. Other Yearly Income can be added more than once. Choose Spouse, Second Job, Business, or Other, or enter a source name. Overview uses that name on the income line. An amount already saved as Spouse / Secondary or Other Yearly Net Salary is kept as an Other source until you change it.
2. **Debts.** Add each balance, rate, minimum payment, and due day. Type the annual rate as 0.032, 3.2, or 3.2%. Those are the same rate. A number of 1 or higher is a percent, so 1 means 1%. A number below 1, with no percent sign, is the decimal. Current Balance is what remains on the payday now in effect, after that day's minimum, interest, and any extra entered on the Pay Schedule. Rank 1 gets the extra payment first. Drag a row, or use Move Up and Move Down, to change that order. When a debt is paid off, the debts still open move up in rank. If that debt is still on the Pay Schedule, its column moves to the right, just before Total Debt. Its minimum joins the extra for the debts still open.
3. **Pay Schedule.** Each row is one payday. A payday that has not arrived shows the balance at the start of that day. On that day it shows the balance after the minimum, interest, and extra. The column titles stay in place while you scroll. A mouse wheel or touchpad scrolls the list under the pointer. Period, Pay Date, Additional, and Total Debt are shaded so they stand apart from the debt columns. Double-click a row to record an extra for that day. Archive Completed Pay Periods files past paydays. Those rows stay under Archives and do not change later.
4. **Overview, Charts, and Interest.** Overview is the snapshot: balances, payoff dates, and debt-to-income. Remaining on Overview is the same balance as Current Balance on Debts: what is left on the payday now in effect, after that day's minimum, interest, and extra. Debt by Debtor, Debt by Type, and Estimated Payoff on Debts are the date with estimated additional payments. Charts and Interest compare additional payments in rank order with minimum payments only. A change on any tab updates these figures immediately.
5. **Saving.** File → Save stores the plan and opens it next time.

The program checks GitHub when it opens. If a newer version is listed, it asks whether to install it. File → Check for Updates runs that check again. Yes downloads the installer and starts it in the program. A browser is not used. The program closes while the installer runs, then the new version opens. Your saved plan stays on the computer. On Linux, Yes downloads the Debian package and starts that installer.

Interest each payday is the balance times the annual rate, divided by the number of pay periods in a year.

## Tabs

- **Overview** — balances, payoff dates, income, and debt-to-income.
- **Pay Schedule** — one row per payday, with extra payments.
- **Debts** — add, edit, reorder, and update balances.
- **Charts** — balances over time. Click a name in the key to show or hide it.
- **Interest** — interest with minimum payments only, compared with extra payments.
- **Archives** — completed pay periods, kept as they were.
- **Settings** — pay frequency, dates, extra per payday, and income.

## File menu

- **New Blank** — start an empty plan.
- **Open, Save, Save As** — plans are JSON files.
- **Export Schedule to Excel** and **Export Archives to Excel**.
- **Undo** and **Redo**.
- **Check for Updates** — compare this copy with the version published on GitHub.
- **Exit**.
