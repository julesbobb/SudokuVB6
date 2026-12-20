# SudokuVB6
Sudoku, written in VB6

Puzzle levels target 44, 41, 38, 35, and 32 starting clues from Very Easy
through Expert. Clues are removed only while the puzzle remains solvable
using naked and hidden singles, which also guarantees a unique solution.
Clue count is a rough difficulty guide, not a precise rating; if the target
cannot be reached after three attempts, the puzzle keeps the fewest clues
found. Creating a puzzle may take longer than before.

Run `Database.sql` to create a new SQL Server database, then run
`GameLogging.sql` against it. For an existing `Suduko` database, run
`GameLogging.sql` to add the game logging tables and columns. Configure the
connection in `modMain.DbInstance` for your SQL Server instance.

Creating a puzzle starts a game; Start resumes a stopped game, while Reset
finishes the current game and resets the timer without clearing the board.
Starting after Reset starts a new game with the current board as its initial
state. Games are recorded only when logged in and **Play Offline** is
unchecked. The checkbox is available only between games; stopping a game pauses
it, so the choice remains locked until Reset or Create. Logging in during a
game does not start recording it. Logging out ends recording for that game,
which can continue offline; logging in again will not resume recording.
To switch accounts during a game, log out first. The board is editable only
while a game is running. Completing the puzzle stops the timer and ends the
game; starting again creates a new game and resets the timer.

`Games.Game` stores the solution in row-major order. `InitialInput` contains
81 row-major digits, with 0 for an empty cell. `GameLocks.Locks` contains
one-based cell indexes in 3-by-3 box order. `GameMoves` records changes in
`MoveID` order using zero-based row-major cell indexes and 0 for an empty
value; notes are not recorded. Stop saves elapsed time and pauses the game;
Reset or creating another puzzle ends it. Old games retain null values for
the new fields. A completed recorded game has status `Completed`.

The recording indicator shows `Recording`, `Recording (paused)`, `Offline`,
`Database unavailable`, or `No active game`. The stopwatch uses elapsed
Windows tick time, so delayed UI timer events do not lose time.

If a database operation fails during a game, play continues without database
access or logging after showing a warning. Unsaved changes are not recovered,
and an existing game record may be incomplete. Logging and login are available
again for the next game (after Reset or Create).

## Windows and SQL Server checks

With VB6, SQL Server, and an existing active login configured, run
`GameLogging.sql` and use a test account and test database:

1. Log in, leave **Play Offline** unchecked, and create a puzzle. Check that
   the indicator says `Recording`, and that `Games` has a new `Running` row
   for that user and a corresponding `GameLocks` row.
2. Enter, replace, and clear a number; verify the ordered `GameMoves` rows.
   Toggle notes and confirm they add no moves. Stop and resume, checking the
   `Stopped` status and elapsed seconds, the paused indicator, and that
   resuming does not create another game.
3. Reset and verify `Reset` and the saved time. Start again and verify a new
   game; create another puzzle and verify the previous game is `Replaced`.
   Log out during a recorded game and verify `LoggedOut`, then confirm play
   continues offline and no later moves are recorded.
4. Play without logging in, and then with **Play Offline** checked. Verify
   no game or moves are created, the indicator says `Offline`, and the
   checkbox cannot be changed during a running or paused game.
5. Complete a recorded puzzle using the stored solution. Verify the last
   move and `Completed` status are saved, the timer stops, the board is
   disabled, and starting again creates a new game with a zeroed timer.
6. During a recorded game, make SQL Server unavailable and enter a move.
   Verify one warning, `Database unavailable`, and continued play without
   further database attempts. Reset or create a game to allow a new attempt.
7. In a separate SQL session, hold an exclusive lock on `GameMoves` inside
   a transaction. Enter a move, wait at least five seconds, then release the
   lock before the command timeout. Verify the stopwatch catches up by at
   least five seconds and that Stop saves the same elapsed time.
