USE [DonaldV2ExamenParcial];
GO

/*
================================================================================
 CARGA CONTROLADA PARA MEJORAR EL MODELO RFM + K-MEANS
 Base: DonaldV2ExamenParcial
 Autor: ChatGPT
 Objetivo:
   Agregar visitas, ordenes, facturas, pagos y detalle de mano de obra a clientes
   existentes para que el analisis RFM tenga variacion real en:
     - Recencia
     - Frecuencia
     - Valor monetario

 IMPORTANTE:
   1. Ejecute primero un BACKUP de la base.
   2. No ejecute esto sobre su base principal si no tiene copia.
   3. Por defecto NO mete millones. Mete una carga suficiente para BI.
   4. Si usa SQL Server Express, NO recomiendo millones por el limite de 10 GB.
   5. Si necesita millones, use SQL Server Developer/Enterprise y aumente
      @EventosMaxPorCliente con cuidado.

 Recomendacion:
   - Para presentacion: @EventosMaxPorCliente = 25 o 50.
   - Para carga pesada: @EventosMaxPorCliente = 100 o mas, solo si tiene espacio.
================================================================================
*/

SET NOCOUNT ON;
SET XACT_ABORT ON;

DECLARE @EventosMaxPorCliente int = 25;  -- Cambiar a 50, 100, 200 si quiere mas carga
DECLARE @LimiteClientes int = NULL;      -- NULL = todos los clientes. Ej: 1000 para prueba
DECLARE @SerieRFM varchar(3) = 'RFM';
DECLARE @PermitirReejecucion bit = 0;    -- 0 evita duplicar datos RFM si ya se corrio
DECLARE @FechaHoy date = CAST(GETDATE() AS date);

BEGIN TRY
    BEGIN TRAN;

    IF DB_NAME() <> 'DonaldV2ExamenParcial'
        RAISERROR('Aviso: revise que esta ejecutando en la base correcta. Base actual: %s', 10, 1, DB_NAME());

    IF OBJECT_ID('dbo.Cliente') IS NULL
        THROW 51000, 'No existe dbo.Cliente. Primero ejecute la estructura de BD2026.', 1;

    IF NOT EXISTS (SELECT 1 FROM dbo.Cliente)
        THROW 51001, 'No hay clientes cargados. Primero cargue clientes.', 1;

    IF @EventosMaxPorCliente < 1
        THROW 51002, '@EventosMaxPorCliente debe ser mayor o igual a 1.', 1;

    IF @PermitirReejecucion = 0
       AND EXISTS (SELECT 1 FROM dbo.DocumentoFiscal WHERE Serie = @SerieRFM)
        THROW 51003, 'Ya existen documentos con Serie RFM. Si desea volver a ejecutar, cambie @PermitirReejecucion = 1 o elimine la carga RFM anterior.', 1;

    DECLARE @TipoFactura int =
    (
        SELECT TOP (1) CodigoTipoDocumentoFiscal
        FROM dbo.TipoDocumentoFiscal
        WHERE Descripcion LIKE '%Factura%'
        ORDER BY CodigoTipoDocumentoFiscal
    );

    IF @TipoFactura IS NULL
        SELECT @TipoFactura = MIN(CodigoTipoDocumentoFiscal)
        FROM dbo.TipoDocumentoFiscal;

    IF @TipoFactura IS NULL
        THROW 51004, 'No hay tipos de documento fiscal.', 1;

    IF OBJECT_ID('tempdb..#Sucursales') IS NOT NULL DROP TABLE #Sucursales;
    IF OBJECT_ID('tempdb..#Empleados') IS NOT NULL DROP TABLE #Empleados;
    IF OBJECT_ID('tempdb..#Automoviles') IS NOT NULL DROP TABLE #Automoviles;
    IF OBJECT_ID('tempdb..#ManoObra') IS NOT NULL DROP TABLE #ManoObra;
    IF OBJECT_ID('tempdb..#TiposPago') IS NOT NULL DROP TABLE #TiposPago;
    IF OBJECT_ID('tempdb..#Materiales') IS NOT NULL DROP TABLE #Materiales;
    IF OBJECT_ID('tempdb..#EventosRFM') IS NOT NULL DROP TABLE #EventosRFM;

    SELECT
        CAST(ROW_NUMBER() OVER (ORDER BY CodigoSucursal) AS int) AS rn,
        CodigoSucursal
    INTO #Sucursales
    FROM dbo.Sucursal;

    SELECT
        CAST(ROW_NUMBER() OVER (ORDER BY CodigoEmpleado) AS int) AS rn,
        CodigoEmpleado
    INTO #Empleados
    FROM dbo.Empleado;

    SELECT
        CAST(ROW_NUMBER() OVER (ORDER BY CodigoAutomovil) AS int) AS rn,
        CodigoAutomovil
    INTO #Automoviles
    FROM dbo.Automovil;

    SELECT
        CAST(ROW_NUMBER() OVER (ORDER BY CodigoManoObra) AS int) AS rn,
        CodigoManoObra
    INTO #ManoObra
    FROM dbo.ManoObra;

    SELECT
        CAST(ROW_NUMBER() OVER (ORDER BY CodigoTipoPago) AS int) AS rn,
        CodigoTipoPago
    INTO #TiposPago
    FROM dbo.TipoPago;

    CREATE TABLE #Materiales
    (
        rn int NOT NULL PRIMARY KEY,
        CodigoMaterial int NOT NULL
    );

    IF OBJECT_ID('dbo.Material') IS NOT NULL
    BEGIN
        INSERT INTO #Materiales (rn, CodigoMaterial)
        SELECT
            CAST(ROW_NUMBER() OVER (ORDER BY CodigoMaterial) AS int) AS rn,
            CodigoMaterial
        FROM dbo.Material;
    END;

    DECLARE @CntSuc int = (SELECT COUNT(*) FROM #Sucursales);
    DECLARE @CntEmp int = (SELECT COUNT(*) FROM #Empleados);
    DECLARE @CntAuto int = (SELECT COUNT(*) FROM #Automoviles);
    DECLARE @CntMO int = (SELECT COUNT(*) FROM #ManoObra);
    DECLARE @CntPago int = (SELECT COUNT(*) FROM #TiposPago);
    DECLARE @CntMat int = (SELECT COUNT(*) FROM #Materiales);

    IF @CntSuc = 0 THROW 51005, 'No hay sucursales.', 1;
    IF @CntEmp = 0 THROW 51006, 'No hay empleados.', 1;
    IF @CntAuto = 0 THROW 51007, 'No hay automoviles.', 1;
    IF @CntMO = 0 THROW 51008, 'No hay mano de obra.', 1;
    IF @CntPago = 0 THROW 51009, 'No hay tipos de pago.', 1;

    CREATE TABLE #EventosRFM
    (
        EventoId int NOT NULL PRIMARY KEY,
        CodigoCliente int NOT NULL,
        CodigoSocio int NOT NULL,
        SegmentoSimulado varchar(40) NOT NULL,
        NumEventoCliente int NOT NULL,
        CodigoSucursal int NOT NULL,
        CodigoEmpleado int NOT NULL,
        CodigoAutomovil int NOT NULL,
        CodigoManoObra int NOT NULL,
        CodigoTipoPago int NOT NULL,
        FechaEvento date NOT NULL,
        ValorTotal money NOT NULL,
        IVA money NOT NULL
    );

    ;WITH Numeros AS
    (
        SELECT TOP (@EventosMaxPorCliente)
            CAST(ROW_NUMBER() OVER (ORDER BY (SELECT NULL)) AS int) AS NumEvento
        FROM sys.all_objects a
        CROSS JOIN sys.all_objects b
    ),
    ClientesOrdenados AS
    (
        SELECT
            c.CodigoCliente,
            c.CodigoSocio,
            CAST(ROW_NUMBER() OVER (ORDER BY c.CodigoCliente) AS int) AS rn
        FROM dbo.Cliente c
    ),
    ClientesBase AS
    (
        SELECT *
        FROM ClientesOrdenados
        WHERE @LimiteClientes IS NULL OR rn <= @LimiteClientes
    ),
    ClientesSegmentados AS
    (
        SELECT
            cb.CodigoCliente,
            cb.CodigoSocio,
            cb.rn,
            seg.SegmentoSimulado,
            CASE seg.SegmentoSimulado
                WHEN 'VIP' THEN
                    CASE WHEN (12 + (ABS(CONVERT(bigint, CHECKSUM(cb.CodigoCliente, 'VIP'))) % 14)) > @EventosMaxPorCliente
                         THEN @EventosMaxPorCliente
                         ELSE CAST(12 + (ABS(CONVERT(bigint, CHECKSUM(cb.CodigoCliente, 'VIP'))) % 14) AS int)
                    END
                WHEN 'FRECUENTE_ACTIVO' THEN
                    CASE WHEN (6 + (ABS(CONVERT(bigint, CHECKSUM(cb.CodigoCliente, 'FREC'))) % 8)) > @EventosMaxPorCliente
                         THEN @EventosMaxPorCliente
                         ELSE CAST(6 + (ABS(CONVERT(bigint, CHECKSUM(cb.CodigoCliente, 'FREC'))) % 8) AS int)
                    END
                WHEN 'RIESGO_ABANDONO' THEN
                    CASE WHEN (4 + (ABS(CONVERT(bigint, CHECKSUM(cb.CodigoCliente, 'RIESGO'))) % 10)) > @EventosMaxPorCliente
                         THEN @EventosMaxPorCliente
                         ELSE CAST(4 + (ABS(CONVERT(bigint, CHECKSUM(cb.CodigoCliente, 'RIESGO'))) % 10) AS int)
                    END
                WHEN 'NUEVO_POTENCIAL' THEN
                    CASE WHEN (1 + (ABS(CONVERT(bigint, CHECKSUM(cb.CodigoCliente, 'NUEVO'))) % 4)) > @EventosMaxPorCliente
                         THEN @EventosMaxPorCliente
                         ELSE CAST(1 + (ABS(CONVERT(bigint, CHECKSUM(cb.CodigoCliente, 'NUEVO'))) % 4) AS int)
                    END
                ELSE
                    CASE WHEN (1 + (ABS(CONVERT(bigint, CHECKSUM(cb.CodigoCliente, 'ESP'))) % 3)) > @EventosMaxPorCliente
                         THEN @EventosMaxPorCliente
                         ELSE CAST(1 + (ABS(CONVERT(bigint, CHECKSUM(cb.CodigoCliente, 'ESP'))) % 3) AS int)
                    END
            END AS EventosCliente
        FROM ClientesBase cb
        CROSS APPLY
        (
            VALUES
            (
                CASE
                    WHEN cb.rn % 100 BETWEEN 1 AND 10 THEN 'VIP'
                    WHEN cb.rn % 100 BETWEEN 11 AND 35 THEN 'FRECUENTE_ACTIVO'
                    WHEN cb.rn % 100 BETWEEN 36 AND 55 THEN 'RIESGO_ABANDONO'
                    WHEN cb.rn % 100 BETWEEN 56 AND 70 THEN 'NUEVO_POTENCIAL'
                    ELSE 'ESPORADICO_BAJO_TICKET'
                END
            )
        ) seg(SegmentoSimulado)
    ),
    EventosBase AS
    (
        SELECT
            cs.CodigoCliente,
            cs.CodigoSocio,
            cs.SegmentoSimulado,
            n.NumEvento,
            cs.EventosCliente
        FROM ClientesSegmentados cs
        INNER JOIN Numeros n
            ON n.NumEvento <= cs.EventosCliente
    )
    INSERT INTO #EventosRFM
    (
        EventoId, CodigoCliente, CodigoSocio, SegmentoSimulado, NumEventoCliente,
        CodigoSucursal, CodigoEmpleado, CodigoAutomovil, CodigoManoObra, CodigoTipoPago,
        FechaEvento, ValorTotal, IVA
    )
    SELECT
        CAST(ROW_NUMBER() OVER (ORDER BY eb.CodigoCliente, eb.NumEvento) AS int) AS EventoId,
        eb.CodigoCliente,
        eb.CodigoSocio,
        eb.SegmentoSimulado,
        eb.NumEvento,
        suc.CodigoSucursal,
        emp.CodigoEmpleado,
        auto.CodigoAutomovil,
        mo.CodigoManoObra,
        tp.CodigoTipoPago,
        DATEADD(DAY, -dias.DiasAtras, @FechaHoy) AS FechaEvento,
        montos.ValorTotal,
        CAST(montos.ValorTotal * 0.12 / 1.12 AS money) AS IVA
    FROM EventosBase eb
    INNER JOIN #Sucursales suc
        ON suc.rn = CAST((ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'SUC'))) % @CntSuc) + 1 AS int)
    INNER JOIN #Empleados emp
        ON emp.rn = CAST((ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'EMP'))) % @CntEmp) + 1 AS int)
    INNER JOIN #Automoviles auto
        ON auto.rn = CAST((ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'AUT'))) % @CntAuto) + 1 AS int)
    INNER JOIN #ManoObra mo
        ON mo.rn = CAST((ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'MO'))) % @CntMO) + 1 AS int)
    INNER JOIN #TiposPago tp
        ON tp.rn = CAST((ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'PAG'))) % @CntPago) + 1 AS int)
    CROSS APPLY
    (
        SELECT
            CAST
            (
                CASE eb.SegmentoSimulado
                    WHEN 'VIP' THEN
                        1 + ((eb.NumEvento - 1) * 7)
                          + (ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'DVIP'))) % 7)
                    WHEN 'FRECUENTE_ACTIVO' THEN
                        5 + ((eb.NumEvento - 1) * 15)
                          + (ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'DFREC'))) % 10)
                    WHEN 'RIESGO_ABANDONO' THEN
                        120 + ((eb.NumEvento - 1) * 15)
                            + (ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'DRIES'))) % 180)
                    WHEN 'NUEVO_POTENCIAL' THEN
                        1 + ((eb.NumEvento - 1) * 5)
                          + (ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'DNUEVO'))) % 25)
                    ELSE
                        60 + ((eb.NumEvento - 1) * 60)
                           + (ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'DESP'))) % 300)
                END AS int
            ) AS DiasAtras
    ) dias
    CROSS APPLY
    (
        SELECT
            CAST
            (
                CASE eb.SegmentoSimulado
                    WHEN 'VIP' THEN
                        1800 + (ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'MVIP'))) % 270000) / 100.0
                    WHEN 'FRECUENTE_ACTIVO' THEN
                        900 + (ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'MFREC'))) % 160000) / 100.0
                    WHEN 'RIESGO_ABANDONO' THEN
                        700 + (ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'MRIES'))) % 250000) / 100.0
                    WHEN 'NUEVO_POTENCIAL' THEN
                        300 + (ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'MNUEVO'))) % 100000) / 100.0
                    ELSE
                        150 + (ABS(CONVERT(bigint, CHECKSUM(eb.CodigoCliente, eb.NumEvento, 'MESP'))) % 65000) / 100.0
                END AS money
            ) AS ValorTotal
    ) montos;

    DECLARE @EventosGenerados int = (SELECT COUNT(*) FROM #EventosRFM);

    IF @EventosGenerados = 0
        THROW 51010, 'No se generaron eventos. Revise @LimiteClientes y @EventosMaxPorCliente.', 1;

    DECLARE @MaxCita int = ISNULL((SELECT MAX(NumeroCita) FROM dbo.Cita), 0);
    DECLARE @MaxOrden int = ISNULL((SELECT MAX(NumeroOrden) FROM dbo.OrdeDeTrabajo), 0);
    DECLARE @MaxDoc int = ISNULL
    (
        (
            SELECT MAX(Numero)
            FROM dbo.DocumentoFiscal
            WHERE Serie = @SerieRFM
              AND CodigoTipoDocumentoFiscal = @TipoFactura
        ), 0
    );

    RAISERROR('Eventos RFM generados: %d', 0, 1, @EventosGenerados) WITH NOWAIT;

    RAISERROR('Insertando Cita...', 0, 1) WITH NOWAIT;
    INSERT INTO dbo.Cita
    (
        NumeroCita, CodigoSucursal, CodigoCliente, FechaCita,
        FechaRecepcion, Observaciones, CodigoEmpleado, CodigoAutomovil
    )
    SELECT
        @MaxCita + e.EventoId,
        e.CodigoSucursal,
        e.CodigoCliente,
        e.FechaEvento,
        DATEADD(MINUTE, 480 + (ABS(CONVERT(bigint, CHECKSUM(e.EventoId, 'REC'))) % 360), CAST(e.FechaEvento AS datetime)),
        CONCAT('Carga RFM - ', e.SegmentoSimulado),
        e.CodigoEmpleado,
        e.CodigoAutomovil
    FROM #EventosRFM e;

    RAISERROR('Insertando OrdeDeTrabajo...', 0, 1) WITH NOWAIT;
    INSERT INTO dbo.OrdeDeTrabajo
    (
        NumeroOrden, FechaOrden, Estado, NumeroCita
    )
    SELECT
        @MaxOrden + e.EventoId,
        e.FechaEvento,
        'CE',
        @MaxCita + e.EventoId
    FROM #EventosRFM e;

    RAISERROR('Insertando DocumentoFiscal...', 0, 1) WITH NOWAIT;
    INSERT INTO dbo.DocumentoFiscal
    (
        CodigoTipoDocumentoFiscal, Serie, Numero, FechaEmision,
        NIT, ValorTotal, IVA, Estado
    )
    SELECT
        @TipoFactura,
        @SerieRFM,
        @MaxDoc + e.EventoId,
        e.FechaEvento,
        LEFT(COALESCE(NULLIF(sn.NIT, ''), 'CF'), 15),
        e.ValorTotal,
        e.IVA,
        'A'
    FROM #EventosRFM e
    INNER JOIN dbo.Cliente c
        ON c.CodigoCliente = e.CodigoCliente
    INNER JOIN dbo.SocioNegocio sn
        ON sn.CodigoSocio = c.CodigoSocio;

    RAISERROR('Insertando DetallePago...', 0, 1) WITH NOWAIT;
    INSERT INTO dbo.DetallePago
    (
        Serie, Numero, CodigoTipoDocumentoFiscal, NumeroPago,
        Valor, CodigoTipoPago
    )
    SELECT
        @SerieRFM,
        @MaxDoc + e.EventoId,
        @TipoFactura,
        1,
        e.ValorTotal,
        e.CodigoTipoPago
    FROM #EventosRFM e;

    RAISERROR('Insertando DetalleManoDeObra...', 0, 1) WITH NOWAIT;
    INSERT INTO dbo.DetalleManoDeObra
    (
        NumeroOrden, NumeroManoDeObra, Unidades, CodigoManoObra,
        FechaInicio, FechaFin, CodigoEmpleado,
        Serie, Numero, CodigoTipoDocumentoFiscal
    )
    SELECT
        @MaxOrden + e.EventoId,
        1,
        1 + CAST((ABS(CONVERT(bigint, CHECKSUM(e.EventoId, 'UND'))) % 3) AS int),
        e.CodigoManoObra,
        DATEADD(MINUTE, 480, CAST(e.FechaEvento AS datetime)),
        DATEADD(MINUTE, 540 + CAST((ABS(CONVERT(bigint, CHECKSUM(e.EventoId, 'FIN'))) % 300) AS int), CAST(e.FechaEvento AS datetime)),
        e.CodigoEmpleado,
        @SerieRFM,
        @MaxDoc + e.EventoId,
        @TipoFactura
    FROM #EventosRFM e;

    IF @CntMat > 0 AND OBJECT_ID('dbo.DetalleMaterial') IS NOT NULL
    BEGIN
        RAISERROR('Insertando DetalleMaterial opcional...', 0, 1) WITH NOWAIT;

        INSERT INTO dbo.DetalleMaterial
        (
            NumeroOrden, NumeroManoDeObra, CodigoMaterial,
            NumeroDetalleMaterial, Unidades, PrecioVenta
        )
        SELECT
            @MaxOrden + e.EventoId,
            1,
            mat.CodigoMaterial,
            linea.NumeroDetalleMaterial,
            CAST(1 + (ABS(CONVERT(bigint, CHECKSUM(e.EventoId, linea.NumeroDetalleMaterial, 'MATUND'))) % 3) AS numeric(14,2)),
            CAST(25 + (ABS(CONVERT(bigint, CHECKSUM(e.EventoId, linea.NumeroDetalleMaterial, 'MATPRE'))) % 75000) / 100.0 AS money)
        FROM #EventosRFM e
        CROSS JOIN (VALUES (1), (2)) linea(NumeroDetalleMaterial)
        INNER JOIN #Materiales mat
            ON mat.rn = CAST((ABS(CONVERT(bigint, CHECKSUM(e.EventoId, linea.NumeroDetalleMaterial, 'MAT'))) % @CntMat) + 1 AS int);
    END;

    RAISERROR('Creando indices recomendados para RFM si no existen...', 0, 1) WITH NOWAIT;

    IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_RFM_Cita_Cliente_Fecha' AND object_id = OBJECT_ID('dbo.Cita'))
        CREATE NONCLUSTERED INDEX IX_RFM_Cita_Cliente_Fecha
        ON dbo.Cita (CodigoCliente, FechaCita, NumeroCita)
        INCLUDE (CodigoSucursal, CodigoEmpleado, CodigoAutomovil);

    IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_RFM_Orden_Cita' AND object_id = OBJECT_ID('dbo.OrdeDeTrabajo'))
        CREATE NONCLUSTERED INDEX IX_RFM_Orden_Cita
        ON dbo.OrdeDeTrabajo (NumeroCita, NumeroOrden, FechaOrden);

    IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_RFM_DMO_Orden_Doc' AND object_id = OBJECT_ID('dbo.DetalleManoDeObra'))
        CREATE NONCLUSTERED INDEX IX_RFM_DMO_Orden_Doc
        ON dbo.DetalleManoDeObra (NumeroOrden, Serie, Numero, CodigoTipoDocumentoFiscal)
        INCLUDE (Unidades, CodigoManoObra, CodigoEmpleado);

    IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_RFM_DocumentoFiscal_Doc' AND object_id = OBJECT_ID('dbo.DocumentoFiscal'))
        CREATE NONCLUSTERED INDEX IX_RFM_DocumentoFiscal_Doc
        ON dbo.DocumentoFiscal (Serie, Numero, CodigoTipoDocumentoFiscal)
        INCLUDE (FechaEmision, ValorTotal, IVA, Estado, NIT);

    IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_RFM_DetallePago_Doc' AND object_id = OBJECT_ID('dbo.DetallePago'))
        CREATE NONCLUSTERED INDEX IX_RFM_DetallePago_Doc
        ON dbo.DetallePago (Serie, Numero, CodigoTipoDocumentoFiscal)
        INCLUDE (NumeroPago, Valor, CodigoTipoPago);

    RAISERROR('Resumen de segmentos simulados:', 0, 1) WITH NOWAIT;

    SELECT
        SegmentoSimulado,
        COUNT(*) AS EventosInsertados,
        COUNT(DISTINCT CodigoCliente) AS ClientesAfectados,
        MIN(FechaEvento) AS FechaMasAntigua,
        MAX(FechaEvento) AS FechaMasReciente,
        CAST(AVG(CAST(ValorTotal AS decimal(18,2))) AS decimal(18,2)) AS TicketPromedio,
        CAST(SUM(CAST(ValorTotal AS decimal(18,2))) AS decimal(18,2)) AS TotalFacturado
    FROM #EventosRFM
    GROUP BY SegmentoSimulado
    ORDER BY TotalFacturado DESC;

    SELECT 'Cita' AS Tabla, COUNT_BIG(*) AS Filas FROM dbo.Cita
    UNION ALL SELECT 'OrdeDeTrabajo', COUNT_BIG(*) FROM dbo.OrdeDeTrabajo
    UNION ALL SELECT 'DetalleManoDeObra', COUNT_BIG(*) FROM dbo.DetalleManoDeObra
    UNION ALL SELECT 'DocumentoFiscal', COUNT_BIG(*) FROM dbo.DocumentoFiscal
    UNION ALL SELECT 'DetallePago', COUNT_BIG(*) FROM dbo.DetallePago
    UNION ALL SELECT 'DetalleMaterial', COUNT_BIG(*) FROM dbo.DetalleMaterial;

    COMMIT TRAN;

    RAISERROR('Carga RFM finalizada correctamente. Vuelva a ejecutar el notebook desde la consulta SQL RFM.', 0, 1) WITH NOWAIT;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0
        ROLLBACK TRAN;

    DECLARE @ErrorMessage nvarchar(4000) = ERROR_MESSAGE();
    DECLARE @ErrorLine int = ERROR_LINE();

    RAISERROR('Error en carga RFM. Linea: %d. Mensaje: %s', 16, 1, @ErrorLine, @ErrorMessage);
END CATCH;
GO
