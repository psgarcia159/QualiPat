USE [admfin_qualidados]
GO

--

DECLARE @dataProcesso	DATETIME	= '2021-12-31'	-- Data para processamento dos saldos
DECLARE @empresa		INT			= 1				-- Código da Empresa

--
-- Atualiza os dados históricos da tabela dbo.Depreciacao
-------------------------------------------------------------------------------
EXEC dbo.sp_upd_RestauraDepreciacao @empresa, @dataProcesso

--

GO