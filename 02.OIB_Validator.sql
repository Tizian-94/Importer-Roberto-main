-------------------------------------------------------------------
-- Provjerava ispravnosti OIB-a
-------------------------------------------------------------------
--Dropaj funkciju ako postoji

IF(OBJECT_ID(N'dbo.CheckOIB', N'FN') IS NOT NULL)
    DROP FUNCTION 
        [dbo].[CheckOIB];
GO

CREATE FUNCTION [dbo].[CheckOIB]
(
    @Oib varchar(20)
)
RETURNS bit
AS
BEGIN
    DECLARE 
        @Res AS bit = 0;
    IF(LEN(@Oib) <> 11)
        BEGIN
            SET @Res = 0;
    END;
        ELSE
        BEGIN
            DECLARE 
                @I AS int = 1;
            DECLARE 
                @A AS int = 10;
            DECLARE 
                @Invalid AS bit = 0;
            WHILE(@I < 11)
                BEGIN
                    DECLARE 
                        @Znamenka AS char = SUBSTRING(@Oib, @I, 1);
                    IF(@Znamenka IN('0', '1', '2', '3', '4', '5', '6', '7', '8', '9'))
                        BEGIN
                            SET @A = @A + CAST(@Znamenka AS int);
                            SET @A = @A % 10;
                            IF(@A = 0)
                                SET @A = 10;
                            SET @A = (@A * 2) % 11;
                    END;
                        ELSE
                        BEGIN
                            SET @Res = 0;
                            SET @Invalid = 1;
                            BREAK;
                    END;
                    SET @I = @I + 1;
    END;
            IF(@Invalid = 0)
                BEGIN
                    DECLARE 
                        @Kontrolni AS int = 11 - @A;
                    IF(@Kontrolni = 10)
                        SET @Kontrolni = 0;
                    DECLARE 
                        @Zadnjaznamenka AS char(1) = SUBSTRING(@Oib, 11, 1);

                    IF(CAST(@Zadnjaznamenka AS int) = @Kontrolni)
                        SET @Res = 1;
            END;
    END;
    RETURN @Res;
END;