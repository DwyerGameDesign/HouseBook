# The House Book 🏈

A family sportsbook for fake coins. Bet on NFL games and player props, and see who finishes each week with the most coins.

- **index.html**: the web page. It's hosted free on GitHub Pages.
- **Code.gs**: the backend. It lives inside a Google Sheet, which stores everything.

Once it's set up, it runs itself:

- **Every hour:** scores update from ESPN, games are marked final, and player props settle from ESPN box scores.
- **Tuesday and Wednesday mornings:** the new week's games and lines load from ESPN, and props are created from Sleeper projections.
- **Every Monday night:** the week's winner shows up on its own.

---

## Part 1: Google Sheet + Apps Script (about 5 minutes)

1. Go to **sheets.new** to create a blank Google Sheet. Name it something like *House Book*.
2. In the menu, click **Extensions → Apps Script**.
3. Delete everything in the editor, paste in all of **Code.gs**, and click **Save** 💾.
4. Click the gear icon (**Project Settings**). Set **Time zone** to *(GMT-05:00) Eastern Time*, so the Tuesday refresh runs at 6am your time.
5. Back in the editor, pick **setup** from the function dropdown at the top and click **Run**.
   - Google will ask you to authorize the script. Click **Review permissions**, choose your account, then **Advanced → Go to House Book (unsafe)** → **Allow**. The warning appears because Google hasn't reviewed a script you wrote yourself. It only touches this Sheet.
   - setup creates the tabs, sets up the hourly and weekly timers, and loads the current NFL week.
6. Click **Deploy → New deployment**.
   - Click the gear next to "Select type" and choose **Web app**.
   - **Execute as:** Me
   - **Who has access:** **Anyone**. This is needed so the page can reach the Sheet.
   - Click **Deploy** and **copy the Web app URL**. It ends in `/exec`.
7. In the Sheet, open the **Settings** tab:
   - **commishPin**: change it from `1234` to your own PIN. This unlocks the Commish tab.
   - **familyPin** (optional): if you set one, everyone enters it once on their phone. It keeps strangers out if your link ever gets shared.

## Part 2: GitHub Pages (about 3 minutes)

1. Open **index.html** in any text editor. Near the bottom, find this line:
   ```js
   const API_URL = 'PASTE_YOUR_WEB_APP_URL_HERE';
   ```
   Paste your Web app URL between the quotes and save.
2. On GitHub, create a new repository, for example `house-book`. It can be public.
3. Click **Add file → Upload files** and upload **index.html**. Then commit.
4. Go to **Settings → Pages**. Under *Build and deployment*, pick **Deploy from a branch**, then **main** and **/ (root)**, and click **Save**.
5. After about a minute, your site is live at `https://YOUR-USERNAME.github.io/house-book/`.

## Part 3: First run

1. Open the site. Patrick, Miri, Emo and Evan are added to the board automatically.
2. Each person opens the link on their phone and picks their name at the top. Their phone remembers it.
3. Tip: tell everyone to add the page to their home screen (**Share → Add to Home Screen**) so it works like an app.

---

## How it plays

- Everyone starts each week with **1,000 coins**. Change `bankroll` in Settings to adjust.
- **Bet types:** spread, moneyline and over/under on every game, plus player props (passing, rushing and receiving yards).
- Spreads, totals and props pay **−110**. Moneylines pay the real odds.
- Bets **lock at kickoff**. You can cancel your own bet any time before then.
- Push rules:
  - A tie against the spread or total is a push, and your stake comes back.
  - A prop on a player who doesn't play is void, and your stake comes back.
- **Weekly winner:** the most coins once every game is final.
- **Season race:** weeks won, then total net coins.

## Commish tools

Open the **Commish** tab and enter your PIN to:

- Force a score update, or reload the week from ESPN.
- Fix any final score or prop result by hand.
- Add your own props, like *"Mom's favorite player over 4.5 catches"*, or a game.
- Add or remove players.

You can also edit any cell directly in the Google Sheet. The page picks up changes within about 30 seconds.

## If something breaks

- **"Can't reach the Google Sheet":** check that `API_URL` is correct and the deployment's access is set to **Anyone**.
- **You changed Code.gs:** go to **Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy**. The URL stays the same.
- **No new games on Tuesday:** in the Sheet, click **🏈 House Book → Load / refresh this week**.
- **A prop didn't settle:** the player's name has to match ESPN's spelling. Fix it in the Commish tab.
- **ESPN or Sleeper changes its data:** these are unofficial, free feeds. Until the script is updated, the commish can enter lines and results by hand.
