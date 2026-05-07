USE [Excel_To_SPI_Importer]

/* BRISANJE VANJSKIH KLJUÈEVA */

-- Drop FK reference na: LCZAJ_Ulice
IF OBJECT_ID('dbo.LCZAJ_Ulice', 'U') IS NOT NULL
BEGIN
    ALTER TABLE [dbo].[LCZAJ_Ulice]
    DROP CONSTRAINT IF EXISTS [FK_LCZAJ_Ulice_LCZAJ_Korisnici];
END

GO

-- Drop FK reference na: LCZAJ_Partneri
IF OBJECT_ID('dbo.LCZAJ_Partneri', 'U') IS NOT NULL
BEGIN
    ALTER TABLE [dbo].[LCZAJ_Partneri]
    DROP CONSTRAINT IF EXISTS [FK_LCZAJ_Partneri_LCZAJ_Korisnici];
END

IF OBJECT_ID('dbo.LCZAJ_Partneri', 'U') IS NOT NULL
BEGIN
    ALTER TABLE [dbo].[LCZAJ_Partneri]
    DROP CONSTRAINT IF EXISTS [FK_LCZAJ_Partneri_LCZAJ_OsobniIdentifikacijskiBrojevi];
END

IF OBJECT_ID('dbo.LCZAJ_Partneri', 'U') IS NOT NULL
BEGIN
    ALTER TABLE [dbo].[LCZAJ_Partneri]
    DROP CONSTRAINT IF EXISTS [LCZAJ_Partneri_LCZAJ_Ulice];
END

GO

/* BRISANJE TABLICA */

-- Drop tablica:
IF OBJECT_ID('dbo.LCZAJ_Korisnici', 'U') IS NOT NULL
    DROP TABLE [dbo].[LCZAJ_Korisnici];

IF OBJECT_ID('dbo.LCZAJ_OsobniIdentifikacijskiBrojevi', 'U') IS NOT NULL
    DROP TABLE [dbo].[LCZAJ_OsobniIdentifikacijskiBrojevi];

IF OBJECT_ID('dbo.LCZAJ_Ulice', 'U') IS NOT NULL
    DROP TABLE [dbo].[LCZAJ_Ulice];

IF OBJECT_ID('dbo.LCZAJ_Partneri', 'U') IS NOT NULL
    DROP TABLE [dbo].[LCZAJ_Partneri];

/* KREIRANJE TABLICA */

/* Korisnici: */
CREATE TABLE [dbo].[LCZAJ_Korisnici]
(
    [KorisniciID]    [smallint] IDENTITY(1, 1) NOT NULL
  , [SifraKorisnika] [varchar](2) NOT NULL
  , [NazivKorisnika] [varchar](40) NOT NULL
  , CONSTRAINT [PK_LCZAJ_Korisnici] PRIMARY KEY([SifraKorisnika])
);

GO

/*  OIB-ovi: */
CREATE TABLE [dbo].[LCZAJ_OsobniIdentifikacijskiBrojevi]
(
    [OsobniIdentifikacijskiBrojeviID] [smallint] IDENTITY(1, 1) NOT NULL
  , [OIB]                             [char](11) NOT NULL
  , CONSTRAINT [PK_LCZAJ_OsobniIdentifikacijskiBrojevi] PRIMARY KEY([OIB])
);

GO

/* Ulice: */
CREATE TABLE [dbo].[LCZAJ_Ulice]
(
    [UliceID]        [smallint] IDENTITY(1, 1) NOT NULL
  , [SifraKorisnika] [varchar](2) NOT NULL
  , [SifraUlice]     [bigint] NOT NULL
  , [NazivUlice]     [varchar](40) NOT NULL
  , CONSTRAINT [PK_LCZAJ_Ulice] PRIMARY KEY([SifraKorisnika], [SifraUlice])
);

-- FK:
ALTER TABLE [dbo].[LCZAJ_Ulice]
WITH NOCHECK
ADD CONSTRAINT [FK_LCZAJ_Ulice_LCZAJ_Korisnici] FOREIGN KEY([SifraKorisnika]) REFERENCES [dbo].[LCZAJ_Korisnici](
    [SifraKorisnika]);

GO

/* Partneri: */
CREATE TABLE [dbo].[LCZAJ_Partneri]
(
    [PartneriID]                    [smallint] IDENTITY(1, 1) NOT NULL
  , [SifraKorisnika]                [varchar](2) NOT NULL
  , [SifraPartnera]                 [varchar](10) NOT NULL
  , [NazivPartnera]                 [varchar](40) NOT NULL
  , [VrstaPartnera]                 [varchar](1) NOT NULL
  , [SifraUlice]                    [bigint] NOT NULL
  , [KucanskiBrojPartnera]          [smallint] NULL
  , [OIB]                           [char](11) NULL
  , CONSTRAINT [PK_LCZAJ_Partneri] PRIMARY KEY([SifraKorisnika], [SifraPartnera])
);

-- FK:
ALTER TABLE [dbo].[LCZAJ_Partneri]
WITH NOCHECK
ADD CONSTRAINT [FK_LCZAJ_Partneri_LCZAJ_Korisnici] FOREIGN KEY([SifraKorisnika]) REFERENCES [dbo].[LCZAJ_Korisnici](
    [SifraKorisnika]);

ALTER TABLE [dbo].[LCZAJ_Partneri]
WITH NOCHECK
ADD CONSTRAINT [LCZAJ_Partneri_LCZAJ_Ulice] FOREIGN KEY([SifraKorisnika], [SifraUlice]) REFERENCES [dbo].[LCZAJ_Ulice](
    [SifraKorisnika]
  , [SifraUlice]);

ALTER TABLE [dbo].[LCZAJ_Partneri]
WITH NOCHECK
ADD CONSTRAINT [FK_LCZAJ_Partneri_LCZAJ_OsobniIdentifikacijskiBrojevi] FOREIGN KEY([OIB]) REFERENCES [dbo].[LCZAJ_OsobniIdentifikacijskiBrojevi](
    [OIB]);

-- CK:
ALTER TABLE [dbo].[LCZAJ_Partneri]
WITH NOCHECK
ADD CONSTRAINT [CK_LCZAJ_Partneri_Vrsta_Partnera] CHECK(([VrstaPartnera] = 'S' -- Strani
                                                         OR [VrstaPartnera] = 'D' -- Domaæi
                                                         OR [VrstaPartnera] = 'E')); -- EU