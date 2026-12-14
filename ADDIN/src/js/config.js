/**
 * ============================================================
 * EPM ADD-IN — CONFIGURACIÓN DE PROVEEDORES DE DATOS
 * ============================================================
 * Parámetros de conexión a BigQuery.
 */
const DracoConfig = {
    // ---------------------------------------------------------
    // Modo de inicio de sesión "OAuth del cliente" (flujo implícito).
    // Auditoría F-10: en PRODUCCIÓN debe quedar en false, de modo que
    // solo se admita el servicio de autenticación (AUTH-BROKER).
    // Ponerlo a true solo en entornos de prueba.
    // ---------------------------------------------------------
    allowSimpleOAuth: true,

    // ---------------------------------------------------------
    // Databricks: permitir conectar con un token personal (PAT) en vez del
    // inicio de sesión OAuth de la pasarela. SOLO PRUEBAS: en producción
    // debe ser false (un PAT es un secreto de larga duración).
    // ---------------------------------------------------------
    allowDatabricksPat: true,

    // Días que se puede recordar el token personal de Databricks en el
    // equipo (casilla «Recordar en este equipo»), cifrado con una clave del
    // navegador no exportable. 0 = no recordar nunca (se pide en cada sesión).
    // Solo tiene efecto con allowDatabricksPat = true.
    rememberDatabricksPatDays: 30,

    // Databricks: al guardar un modelo semántico, crear/actualizar también su
    // Metric View (<catálogo>.<esquema>.<modelo>_metrics, con el modelo de
    // Draco en sus propiedades) para poder abrirlo desde cualquier Excel.
    // Necesita permiso CREATE TABLE en el esquema y la pasarela sin READ_ONLY.
    databricksPublishMetricView: true,

    // ---------------------------------------------------------
    // Snowflake (vía SNOWFLAKE-GATEWAY). OAuth con cliente PÚBLICO + PKCE.
    // snowflakeClientId: client ID por defecto (tu SECURITY INTEGRATION de
    // pruebas); cada conexión puede indicar el del cliente. No es secreto.
    // ---------------------------------------------------------
    snowflakeClientId: "m6fB0orhRaDGx6UBtpOKQWxXlKQ=",
    snowflakeScopes: "refresh_token",
    // Token de acceso programático (PAT) de Snowflake. SOLO PRUEBAS.
    allowSnowflakePat: true,
    rememberSnowflakePatDays: 30,
    // Máximo de filas que se traen de Snowflake en un informe.
    snowflakeMaxResultRows: 500000,

    // ---------------------------------------------------------
    // Excel / SharePoint (js/msExcelSource.js): login de Microsoft Entra ID
    // con la misma app que Microsoft Fabric (cliente público SPA + PKCE).
    // msGraphClientId vacío = se usa fabricClientId. Cada conexión puede
    // indicar el suyo. Permisos delegados de Microsoft Graph que necesita la
    // app: Files.Read.All y Sites.Read.All. URI de redirección (SPA):
    // https://draco-epm.es/ADDIN/src/auth-callback-fabric.html
    // msGraphTenant vacío = "organizations" (cualquier cuenta de trabajo).
    // ---------------------------------------------------------
    msGraphClientId: "",
    msGraphTenant: "",

    // Precio on-demand de BigQuery por TiB facturado (USD) para estimar el
    // coste de cada consulta en el Diagnóstico. 6,25 es el precio de lista
    // en EE. UU.; en otras regiones varía. Con reservas/editions el coste
    // real es la capacidad contratada: la estimación solo sirve para comparar.
    bigqueryPricePerTiB: 6.25,

    // ---------------------------------------------------------
    // Auditoría F-15: celdas de depuración de EDIT_REPORT (SQL, JSON de
    // resultados y trazas de planificación). En false no se guardan en el
    // libro; ponerlo a true solo para diagnosticar un problema.
    // ---------------------------------------------------------
    debugWorkbookCells: false,

    // ---------------------------------------------------------
    // PRUEBA: ¿qué hace que Excel salte a la pestaña Inicio al actualizar?
    //   busyIndicatorInSheet: false -> el «Actualizando…» no se dibuja en
    //     la hoja (sin forma); solo queda el estado del panel.
    //   suspendScreenUpdating: false -> no se congela el repintado de la
    //     pantalla durante la actualización (puede parpadear más).
    //   manualCalculation: false -> no se pasa el cálculo a manual mientras
    //     se pinta (puede ir más lento con muchas fórmulas).
    // Cambiar UNO cada vez, actualizar y ver si deja de saltar.
    // ---------------------------------------------------------
    busyIndicatorInSheet: true,
    suspendScreenUpdating: true,
    manualCalculation: true,
    // ---------------------------------------------------------
    // BigQuery (Google OAuth 2.0)
    // ---------------------------------------------------------
    // El OAuth Client ID NO va aquí: lo configura cada cliente en su
    // conexión (o usa su servicio de autenticación). Ver js/google-auth.js.
    // Cloud Storage (abrir/guardar en bucket, subida de ficheros). Desactivado:
    // la pantalla de consentimiento de Google solo pide BigQuery y el email.
    // Ponerlo a true si se usan buckets.
    useCloudStorage: false,

    get googleScopes() {
        return [
            "https://www.googleapis.com/auth/bigquery",
            ...(this.useCloudStorage ? ["https://www.googleapis.com/auth/devstorage.read_write"] : []),
            "https://www.googleapis.com/auth/userinfo.email"
        ].join(" ");
    }
};
