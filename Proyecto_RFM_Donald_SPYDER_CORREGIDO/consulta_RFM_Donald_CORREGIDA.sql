WITH Clientes AS (
    SELECT
        c.CodigoCliente,
        c.CodigoSocio,
        NombreCliente = COALESCE(
            NULLIF(LTRIM(RTRIM(CONCAT(
                sn.PrimerNombre, ' ',
                sn.SegundoNombre, ' ',
                sn.PrimerApellido, ' ',
                sn.SegundoApellido
            ))), ''),
            NULLIF(LTRIM(RTRIM(sn.RazonSocial)), ''),
            CONCAT('Cliente ', c.CodigoCliente)
        ),
        sn.NIT,
        sn.CUI,
        sn.Genero
    FROM dbo.Cliente c
    INNER JOIN dbo.SocioNegocio sn
        ON sn.CodigoSocio = c.CodigoSocio
),
Visitas AS (
    SELECT
        c.CodigoCliente,
        COUNT(DISTINCT ci.NumeroCita) AS FrecuenciaVisitas,
        COUNT(DISTINCT ot.NumeroOrden) AS FrecuenciaOrdenes,
        MAX(CAST(COALESCE(ot.FechaOrden, ci.FechaRecepcion, ci.FechaCita) AS date)) AS UltimaVisitaOperativa
    FROM dbo.Cliente c
    LEFT JOIN dbo.Cita ci
        ON ci.CodigoCliente = c.CodigoCliente
    LEFT JOIN dbo.OrdeDeTrabajo ot
        ON ot.NumeroCita = ci.NumeroCita
    GROUP BY c.CodigoCliente
),
FacturasUnicas AS (
    SELECT DISTINCT
        c.CodigoCliente,
        df.CodigoTipoDocumentoFiscal,
        df.Serie,
        df.Numero,
        CAST(df.FechaEmision AS date) AS FechaEmision,
        CAST(df.ValorTotal AS decimal(18,2)) AS ValorTotal,
        df.Estado
    FROM dbo.Cliente c
    INNER JOIN dbo.Cita ci
        ON ci.CodigoCliente = c.CodigoCliente
    INNER JOIN dbo.OrdeDeTrabajo ot
        ON ot.NumeroCita = ci.NumeroCita
    INNER JOIN dbo.DetalleManoDeObra dmo
        ON dmo.NumeroOrden = ot.NumeroOrden
    INNER JOIN dbo.DocumentoFiscal df
        ON df.Serie = dmo.Serie
       AND df.Numero = dmo.Numero
       AND df.CodigoTipoDocumentoFiscal = dmo.CodigoTipoDocumentoFiscal
    WHERE df.ValorTotal IS NOT NULL
),
Facturacion AS (
    SELECT
        CodigoCliente,
        COUNT(*) AS CantidadFacturas,
        SUM(ValorTotal) AS ValorMonetario,
        AVG(ValorTotal) AS TicketPromedio,
        MAX(FechaEmision) AS UltimaFactura
    FROM FacturasUnicas
    GROUP BY CodigoCliente
),
UltimoEvento AS (
    SELECT
        CodigoCliente,
        MAX(FechaEvento) AS UltimoEvento
    FROM (
        SELECT CodigoCliente, UltimaVisitaOperativa AS FechaEvento
        FROM Visitas
        WHERE UltimaVisitaOperativa IS NOT NULL
        UNION ALL
        SELECT CodigoCliente, UltimaFactura AS FechaEvento
        FROM Facturacion
        WHERE UltimaFactura IS NOT NULL
    ) e
    GROUP BY CodigoCliente
),
RFM AS (
    SELECT
        cl.CodigoCliente,
        cl.CodigoSocio,
        cl.NombreCliente,
        cl.NIT,
        cl.CUI,
        cl.Genero,
        ISNULL(v.FrecuenciaVisitas, 0) AS FrecuenciaVisitas,
        ISNULL(v.FrecuenciaOrdenes, 0) AS FrecuenciaOrdenes,
        ISNULL(f.CantidadFacturas, 0) AS CantidadFacturas,
        CAST(ISNULL(f.ValorMonetario, 0) AS decimal(18,2)) AS ValorMonetario,
        CAST(ISNULL(f.TicketPromedio, 0) AS decimal(18,2)) AS TicketPromedio,
        ue.UltimoEvento,
        DATEDIFF(DAY, ue.UltimoEvento, CAST(GETDATE() AS date)) AS RecenciaDias
    FROM Clientes cl
    LEFT JOIN Visitas v
        ON v.CodigoCliente = cl.CodigoCliente
    LEFT JOIN Facturacion f
        ON f.CodigoCliente = cl.CodigoCliente
    LEFT JOIN UltimoEvento ue
        ON ue.CodigoCliente = cl.CodigoCliente
    WHERE ISNULL(v.FrecuenciaVisitas, 0) > 0
       OR ISNULL(v.FrecuenciaOrdenes, 0) > 0
       OR ISNULL(f.ValorMonetario, 0) > 0
)
SELECT 
    CodigoCliente,
    CodigoSocio,
    NombreCliente,
    NIT,
    CUI,
    Genero,
    FrecuenciaVisitas,
    FrecuenciaOrdenes,
    CantidadFacturas,
    ValorMonetario,
    TicketPromedio,
    UltimoEvento,
    RecenciaDias
FROM RFM
ORDER BY ValorMonetario DESC, FrecuenciaVisitas DESC;
