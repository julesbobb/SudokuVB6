USE [Suduko]
GO

-- This script can also be run against an existing Suduko database.
IF OBJECT_ID(N'dbo.Games', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Games (
        GameID int IDENTITY(1,1) NOT NULL PRIMARY KEY,
        UserID int NOT NULL,
        Game varchar(200) NOT NULL,
        Difficulty int NOT NULL
    )
END
GO

IF COL_LENGTH('dbo.Games', 'InitialInput') IS NULL
    ALTER TABLE dbo.Games ADD InitialInput varchar(81) NULL
IF COL_LENGTH('dbo.Games', 'StartedAt') IS NULL
    ALTER TABLE dbo.Games ADD StartedAt datetime NULL
IF COL_LENGTH('dbo.Games', 'EndedAt') IS NULL
    ALTER TABLE dbo.Games ADD EndedAt datetime NULL
IF COL_LENGTH('dbo.Games', 'GameStatus') IS NULL
    ALTER TABLE dbo.Games ADD GameStatus varchar(20) NULL
IF COL_LENGTH('dbo.Games', 'ElapsedSeconds') IS NULL
    ALTER TABLE dbo.Games ADD ElapsedSeconds int NULL
GO

IF OBJECT_ID(N'dbo.GameLocks', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.GameLocks (
        GameLockID int IDENTITY(1,1) NOT NULL PRIMARY KEY,
        GameID int NOT NULL REFERENCES dbo.Games(GameID),
        Locks varchar(300) NOT NULL
    )
END
GO

IF OBJECT_ID(N'dbo.GameMoves', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.GameMoves (
        MoveID int IDENTITY(1,1) NOT NULL PRIMARY KEY,
        GameID int NOT NULL REFERENCES dbo.Games(GameID),
        CellIndex int NOT NULL CHECK (CellIndex BETWEEN 0 AND 80),
        OldValue int NOT NULL CHECK (OldValue BETWEEN 0 AND 9),
        NewValue int NOT NULL CHECK (NewValue BETWEEN 0 AND 9),
        MovedAt datetime NOT NULL DEFAULT GETDATE()
    )
    CREATE INDEX IX_GameMoves_GameID_MoveID ON dbo.GameMoves(GameID, MoveID)
END
GO
