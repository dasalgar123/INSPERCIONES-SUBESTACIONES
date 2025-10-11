package com.example.version21

import android.Manifest
import android.app.DatePickerDialog
import android.app.TimePickerDialog
import android.content.ContentValues
import android.content.pm.PackageManager
import android.graphics.Color
import android.os.Build
import android.os.Bundle
import android.os.Environment
import android.provider.MediaStore
import android.view.View
import android.widget.*
import androidx.appcompat.app.AppCompatActivity
import androidx.core.app.ActivityCompat
import androidx.core.content.ContextCompat
import org.apache.poi.ss.usermodel.CellType
import org.apache.poi.ss.util.CellReference
import org.apache.poi.xssf.usermodel.XSSFWorkbook
import androidx.activity.result.contract.ActivityResultContracts
import android.net.Uri
import java.io.File
import java.io.FileOutputStream
import java.text.SimpleDateFormat
import androidx.core.content.FileProvider
import java.io.IOException
import android.view.ViewGroup
import org.apache.poi.ss.usermodel.ClientAnchor
import org.apache.poi.ss.usermodel.Workbook
import java.util.*

class PlantaTibuActivity : AppCompatActivity() {

    // Declaración de variables
    private lateinit var editTextOT: EditText
    private lateinit var editTextFecha: EditText
    private lateinit var editTextHora: EditText
    private lateinit var editTextEjecuto: EditText
    private lateinit var btnGuardar: Button
    private lateinit var editObservaciones: EditText
    private lateinit var radioGroupAseo: RadioGroup
    private lateinit var radioGroupConexionado: RadioGroup
    private lateinit var radioGroupAlarmas: RadioGroup
    private lateinit var imageViewFirma: ImageView
    private var imageUriFirma: Uri? = null
    private lateinit var btnFirmar: Button
    private val getContentFirma =
        registerForActivityResult(ActivityResultContracts.GetContent()) { uri: Uri? ->
            uri?.let {
                imageUriFirma = it
                imageViewFirma.setImageURI(it)
            }
        }


    private val excelFileName = "Tibu.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101


    // Opciones de los spinners
    private val spinnerOptions = arrayOf("√", "X", "P", "U", "N.A")

    // IDs de todos los spinners para las obciones
    private val spinnerIds = listOf(
        R.id.spinnerPorcelanaIL480,
        R.id.spinnerPorcelanaIL432,
        R.id.spinnerPorcelanaIT442,
        R.id.spinnerPorcelanaIT452,
        R.id.spinnerConectoresIL480,
        R.id.spinnerConectoresIL432,
        R.id.spinnerConectoresIT442,
        R.id.spinnerConectoresIT452,
        R.id.spinnerSF6IL480,
        R.id.spinnerSF6IL432,
        R.id.spinnerSF6IT442,
        R.id.spinnerSF6IT452,
        R.id.spinnerBornerasIL480,
        R.id.spinnerBornerasIL432,
        R.id.spinnerBornerasIT442,
        R.id.spinnerBornerasIT452,
        R.id.spinnerCableadoIL480,
        R.id.spinnerCableadoIL432,
        R.id.spinnerCableadoIT442,
        R.id.spinnerCableadoIT452,
        R.id.spinnerBreakerIL480,
        R.id.spinnerBreakerIL432,
        R.id.spinnerBreakerIT442,
        R.id.spinnerBreakerIT452,
        R.id.spinnerIluminacionIL480,
        R.id.spinnerIluminacionIL432,
        R.id.spinnerIluminacionIT442,
        R.id.spinnerIluminacionIT452,
        R.id.spinnerLimpiezaIL480,
        R.id.spinnerLimpiezaIL432,
        R.id.spinnerLimpiezaIT442,
        R.id.spinnerLimpiezaIT452,
        R.id.spinnerMandosIL480,
        R.id.spinnerMandosIL432,
        R.id.spinnerMandosIT442,
        R.id.spinnerMandosIT452,
        R.id.spinnerPilotosIL480,
        R.id.spinnerPilotosIL432,
        R.id.spinnerPilotosIT442,
        R.id.spinnerPilotosIT452,
        R.id.spinnerMecanicoIL480,
        R.id.spinnerMecanicoIL432,
        R.id.spinnerMecanicoIT442,
        R.id.spinnerMecanicoIT452,
        R.id.spinnerGabControlIL480,
        R.id.spinnerGabControlIL432,
        R.id.spinnerGabControlIT442,
        R.id.spinnerGabControlIT452,
        R.id.spinnerAisladoresIL480,
        R.id.spinnerAisladoresIL432,
        R.id.spinnerAisladoresIT442,
        R.id.spinnerAisladoresIT452,
        R.id.spinnerTierraIL480,
        R.id.spinnerTierraIL432,
        R.id.spinnerTierraIT442,
        R.id.spinnerTierraIT452,
        R.id.spinnerDPSIL480,
        R.id.spinnerDPSIL432,
        R.id.spinnerDPSIT442,
        R.id.spinnerDPSIT452,
        R.id.spinnerConectoresSL819,
        R.id.spinnerConectoresSL839,
        R.id.spinnerConectoresSL427,
        R.id.spinnerConectoresSL433,
        R.id.spinnerConectoresSL452,
        R.id.spinnerConectoresSL442,
        R.id.spinnerPorcelanaSL819,
        R.id.spinnerPorcelanaSL839,
        R.id.spinnerPorcelanaSL427,
        R.id.spinnerPorcelanaSL433,
        R.id.spinnerPorcelanaSL452,
        R.id.spinnerPorcelanaSL442,
        R.id.spinnerMecanismoSL819,
        R.id.spinnerMecanismoSL839,
        R.id.spinnerMecanismoSL427,
        R.id.spinnerMecanismoSL433,
        R.id.spinnerMecanismoSL452,
        R.id.spinnerMecanismoSL442,
        R.id.spinnerAccionamientoSL819,
        R.id.spinnerAccionamientoSL839,
        R.id.spinnerAccionamientoSL427,
        R.id.spinnerAccionamientoSL433,
        R.id.spinnerAccionamientoSL452,
        R.id.spinnerAccionamientoSL442,
        R.id.spinnerGabControlSL819,
        R.id.spinnerGabControlSL839,
        R.id.spinnerGabControlSL427,
        R.id.spinnerGabControlSL433,
        R.id.spinnerGabControlSL452,
        R.id.spinnerGabControlSL442,
        R.id.spinnerAisladoresSL819,
        R.id.spinnerAisladoresSL839,
        R.id.spinnerAisladoresSL427,
        R.id.spinnerAisladoresSL433,
        R.id.spinnerAisladoresSL452,
        R.id.spinnerAisladoresSL442,
        R.id.spinnerPuestaTierraSL819,
        R.id.spinnerPuestaTierraSL839,
        R.id.spinnerPuestaTierraSL427,
        R.id.spinnerPuestaTierraSL433,
        R.id.spinnerPuestaTierraSL452,
        R.id.spinnerPuestaTierraSL442,
        R.id.spinnerConectoresTI452,
        R.id.spinnerConectoresTI432,
        R.id.spinnerConectoresTI480,
        R.id.spinnerConectoresTI442,
        R.id.spinnerConectoresTU480,
        R.id.spinnerConectoresTU432,
        R.id.spinnerConectoresFP432,
        R.id.spinnerConectoresFP480,
        R.id.spinnerPorcelanaTI452,
        R.id.spinnerPorcelanaTI432,
        R.id.spinnerPorcelanaTI480,
        R.id.spinnerPorcelanaTI442,
        R.id.spinnerPorcelanaTU480,
        R.id.spinnerPorcelanaTU432,
        R.id.spinnerPorcelanaFP432,
        R.id.spinnerPorcelanaFP480,
        R.id.spinnerAgrupamientoTI452,
        R.id.spinnerAgrupamientoTI432,
        R.id.spinnerAgrupamientoTI480,
        R.id.spinnerAgrupamientoTI442,
        R.id.spinnerAgrupamientoTU480,
        R.id.spinnerAgrupamientoTU432,
        R.id.spinnerAgrupamientoFP432,
        R.id.spinnerAgrupamientoFP480,
        R.id.spinnerLimpiezaTI452,
        R.id.spinnerLimpiezaTI432,
        R.id.spinnerLimpiezaTI480,
        R.id.spinnerLimpiezaTI442,
        R.id.spinnerLimpiezaTU480,
        R.id.spinnerLimpiezaTU432,
        R.id.spinnerLimpiezaFP432,
        R.id.spinnerLimpiezaFP480,
        R.id.spinnerCableadoTI452,
        R.id.spinnerCableadoTI432,
        R.id.spinnerCableadoTI480,
        R.id.spinnerCableadoTI442,
        R.id.spinnerCableadoTU480,
        R.id.spinnerCableadoTU432,
        R.id.spinnerCableadoFP432,
        R.id.spinnerCableadoFP480,
        R.id.spinnerPuestaTierraTI452,
        R.id.spinnerPuestaTierraTI432,
        R.id.spinnerPuestaTierraTI480,
        R.id.spinnerPuestaTierraTI442,
        R.id.spinnerPuestaTierraTU480,
        R.id.spinnerPuestaTierraTU432,
        R.id.spinnerPuestaTierraFP432,
        R.id.spinnerPuestaTierraFP480,
        R.id.spinnerConectoresT1,
        R.id.spinnerConectoresT2,
        R.id.spinnerBujesAltaT1,
        R.id.spinnerBujesAltaT2,
        R.id.spinnerBujesBajaT1,
        R.id.spinnerBujesBajaT2,
        R.id.spinnerTermometroAceiteT1,
        R.id.spinnerTermometroAceiteT2,
        R.id.spinnerTermometroDevanadoT1,
        R.id.spinnerTermometroDevanadoT2,
        R.id.spinnerCablePotenciaT1,
        R.id.spinnerCablePotenciaT2,
        R.id.spinnerBreakerT1,
        R.id.spinnerBreakerT2,
        R.id.spinnerBorneaT1,
        R.id.spinnerBorneaT2,
        R.id.spinnerCableadoT1,
        R.id.spinnerCableadoT2,
        R.id.spinnerIluminacionT1,
        R.id.spinnerIluminacionT2,
        R.id.spinnerLimpiezaT1,
        R.id.spinnerLimpiezaT2,
        R.id.spinnerMandosT1,
        R.id.spinnerMandosT2,
        R.id.spinnerPorcelanaOT11,
        R.id.spinnerPorcelanaO11,
        R.id.spinnerPorcelanaG11,
        R.id.spinnerConectoresOT11,
        R.id.spinnerConectoresO11,
        R.id.spinnerConectoresG11,
        R.id.spinnerPresionSF6OT11,
        R.id.spinnerPresionSF6O11,
        R.id.spinnerPresionSF6G11,
        R.id.spinnerBornerasOT11,
        R.id.spinnerBornerasO11,
        R.id.spinnerBornerasG11,
        R.id.spinnerCableadoOT11,
        R.id.spinnerCableadoO11,
        R.id.spinnerCableadoG11,
        R.id.spinnerBreakerOT11,
        R.id.spinnerBreakerO11,
        R.id.spinnerBreakerG11,
        R.id.spinnerIluminacionOT11,
        R.id.spinnerIluminacionO11,
        R.id.spinnerIluminacionG11,
        R.id.spinnerLimpiezaOT11,
        R.id.spinnerLimpiezaO11,
        R.id.spinnerLimpiezaG11,
        R.id.spinnerMandosOT11,
        R.id.spinnerMandosO11,
        R.id.spinnerMandosG11,
        R.id.spinnerPilotosOT11,
        R.id.spinnerPilotosO11,
        R.id.spinnerPilotosG11,
        R.id.spinnerStmaMecanicoOT11,
        R.id.spinnerStmaMecanicoO11,
        R.id.spinnerStmaMecanicoG11,
        R.id.spinnerGabControlOT11,
        R.id.spinnerGabControlO11,
        R.id.spinnerGabControlG11,
        R.id.spinnerAisladoresOT11,
        R.id.spinnerAisladoresO11,
        R.id.spinnerAisladoresG11,
        R.id.spinnerPuestaTierraOT11,
        R.id.spinnerPuestaTierraO11,
        R.id.spinnerPuestaTierraG11,
        R.id.spinnerPresNomSF6OT11,
        R.id.spinnerPresNomSF6O11,
        R.id.spinnerPresNomSF6G11,
        R.id.spinnerPresSF6LeidaOT11,
        R.id.spinnerPresSF6LeidaO11,
        R.id.spinnerPresSF6LeidaG11,
        R.id.spinnerNumOperacionesOT11,
        R.id.spinnerNumOperacionesO11,
        R.id.spinnerNumOperacionesG11,
        R.id.spinnerConectoresSLG11,
        R.id.spinnerConectoresSBG11,
        R.id.spinnerConectoresOT11Corr,
        R.id.spinnerConectoresG11Corr,
        R.id.spinnerConectoresOT11Tens,
        R.id.spinnerPorcelanaSLG11,
        R.id.spinnerPorcelanaSBG11,
        R.id.spinnerPorcelanaOT11Corr,
        R.id.spinnerPorcelanaG11Corr,
        R.id.spinnerPorcelanaOT11Tens,
        R.id.spinnerMecanismoSLG11,
        R.id.spinnerMecanismoSBG11,
        R.id.spinnerMecanismoOT11Corr,
        R.id.spinnerMecanismoG11Corr,
        R.id.spinnerMecanismoOT11Tens,
        R.id.spinnerAccionamientoSLG11,
        R.id.spinnerAccionamientoSBG11,
        R.id.spinnerAccionamientoOT11Corr,
        R.id.spinnerAccionamientoG11Corr,
        R.id.spinnerAccionamientoOT11Tens,
        R.id.spinnerGabControlSLG11,
        R.id.spinnerGabControlSBG11,
        R.id.spinnerGabControlOT11Corr,
        R.id.spinnerGabControlG11Corr,
        R.id.spinnerGabControlOT11Tens,
        R.id.spinnerAisladoresSLG11,
        R.id.spinnerAisladoresSBG11,
        R.id.spinnerAisladoresOT11Corr,
        R.id.spinnerAisladoresG11Corr,
        R.id.spinnerAisladoresOT11Tens,
        R.id.spinnerPuestaTierraSLG11,
        R.id.spinnerPuestaTierraSBG11,
        R.id.spinnerPuestaTierraOT11Corr,
        R.id.spinnerPuestaTierraG11Corr,
        R.id.spinnerPuestaTierraOT11Tens,
        R.id.spinnerRelesProteccion,
        R.id.spinnerEquiposMedida,
        R.id.spinnerMandos,
        R.id.spinnerSenializaciones,
        R.id.spinnerBorneras,
        R.id.spinnerCableado,
        R.id.spinnerCablesPotencia,
        R.id.spinnerAisladoresCuchillas,
        R.id.spinnerBreaker,
        R.id.spinnerIluminacionCeldas,
        R.id.spinnerResortes,
        R.id.spinnerRuidos,
        R.id.spinnerPilotos,
        R.id.spinnerLimpieza,
        R.id.spinnerDpsLinea,
        R.id.spinnerConectoresCuchillas,

        )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "J5",
        R.id.editFecha to "AP6",
        R.id.editHora to "BJ6",
        R.id.editEjecuto to "J6",
        R.id.editPresionLeidaIL480 to "BA13",
        R.id.editManiobrasIL480 to "BK13",
        R.id.editPresionLeidaIL432 to "BA15",
        R.id.editManiobrasIL432 to "BK15",
        R.id.editPresionLeidaIT442 to "BA17",
        R.id.editManiobrasIT442 to "BK17",
        R.id.editPresionLeidaIT452 to "BA19",
        R.id.editManiobrasIT452 to "BK19",
        R.id.editObservaciones to "AF22",
        R.id.editObservaciones2 to "AU31",
        R.id.editFaseR_FP432 to "BF42",
        R.id.editFaseS_FP432 to "BK42",
        R.id.editFaseT_FP432 to "BP42",
        R.id.editFaseR_FP480 to "BF43",
        R.id.editFaseS_FP480 to "BK43",
        R.id.editFaseT_FP480 to "BP43",
        R.id.editObservaciones3 to "AU45",
        R.id.imageViewFirma to "K118",
        R.id.editAceiteT1 to "P62",
        R.id.editATT1 to "U62",
        R.id.editBTT1 to "Z62",
        R.id.editSilicaTrafoT1 to "AF62",
        R.id.editSilicaCommT1 to "AM62",
        R.id.editPosicionT1 to "AT62",
        R.id.editManiobrasT1 to "BA62",
        R.id.editContDescFaseR to "G65",
        R.id.editContDescFaseS to "G66",
        R.id.editContDescFaseT to "G67",
        R.id.editObservaciones4 to "P68",
        R.id.editAceiteSiemens to "P71",
        R.id.editATSiemens to "U71",
        R.id.editBTSiemens to "Z71",
        R.id.editTrafoSiemens to "AF71",
        R.id.editCommSiemens to "AM71",
        R.id.editPosicionSiemens to "AT71",
        R.id.editNoManSiemens to "BA71",
        R.id.editContDesc2FaseR to "G74",
        R.id.editContDesc2FaseS to "G75",
        R.id.editContDesc2FaseT to "G76",
        R.id.editObservaciones5 to "P77",
        R.id.editObservaciones6 to "AN90",
        R.id.editTextVoltajeLeidoRect to "AP99",
        R.id.editTextVoltajeMedidoRect to "BA99",
        R.id.editTextCorrienteLeidaRect to "AP100",
        R.id.editTextCorrienteMedidaRect to "BA100",
        R.id.editObservaciones7 to "AH102",
        R.id.editTextVoltajeBancoBatCuartoBateria to "K112",
        R.id.editTextExtractorCuartoBateria to "V112",
        R.id.editObservaciones8 to "A114",
        R.id.editTextVoltBateriaPlantaEmergencia to "AI112",
        R.id.editTextHorasTrabajoPlantaEmergencia to "AU112",
        R.id.editObservaciones9 to "Y114",

        //Radio Buttons
        R.id.radioCuba80 to "BJ63",
        R.id.radioCuba25 to "BJ65",
        R.id.radioCuba20 to "BJ67",
        R.id.radioOLTC80 to "BS63",
        R.id.radioOLTC25 to "BS65",
        R.id.radioOLTC20 to "BS67",
        R.id.radioCuba80_2 to "BJ72",
        R.id.radioCuba25_2 to "BJ74",
        R.id.radioCuba20_2 to "BJ76",
        R.id.radioOLTC80_2 to "BS72",
        R.id.radioOLTC25_2 to "BS74",
        R.id.radioOLTC20_2 to "BS76",
        R.id.radioAseoRectOptimo to "AU95",
        R.id.radioAseoRectRegular to "BD95",
        R.id.radioConexionadoRectOptimo to "AU96",
        R.id.radioConexionadoRectRegular to "BD96",
        R.id.radioAlarmasRectOptimo to "AU97",
        R.id.radioAlarmasRectRegular to "BD97",
        R.id.radioMedidasTensionRectOptimas to "AU98",
        R.id.radioMedidasTensionRectFueraServicio to "BD98",
        R.id.radioIluminacionOptimoCuartoBateria to "O107",
        R.id.radioIluminacionRegularCuartoBateria to "V107",
        R.id.radioAseoOptimoCuartoBateria to "O108",
        R.id.radioAseoRegularCuartoBateria to "V108",
        R.id.radioNivelAguaNormalCuartoBateria to "O109",
        R.id.radioNivelAguaBajoCuartoBateria to "V109",
        R.id.radioSulfatoBornesSiCuartoBateria to "O110",
        R.id.radioSulfatoBornesNoCuartoBateria to "V110",
        R.id.radioCargadorBateriasSiCuartoBateria to "O111",
        R.id.radioCargadorBateriasNoCuartoBateria to "V111",
        R.id.radioNivelAceiteNormalPlantaEmergencia to "AN107",
        R.id.radioNivelAceiteBajoPlantaEmergencia to "AU107",
        R.id.radioNivelAguaNormalPlantaEmergencia to "AN108",
        R.id.radioNivelAguaBajoPlantaEmergencia to "AU108",
        R.id.radioNivelCombustibleNormalPlantaEmergencia to "AN109",
        R.id.radioNivelCombustibleBajoPlantaEmergencia to "AU109",
        R.id.radioIluminacionOptimoPlantaEmergencia to "AN110",
        R.id.radioIluminacionRegularPlantaEmergencia to "AU110",
        R.id.radioAseoOptimoPlantaEmergencia to "AN111",
        R.id.radioAseoRegularPlantaEmergencia to "AU111",
        R.id.radioIluminacionOptimaPatio to "BJ107",
        R.id.radioIluminacionRegularPatio to "BR107",
        R.id.radioLumDefectuosaSiPatio to "BJ108",
        R.id.radioLumDefectuosaNoPatio to "BR108",
        R.id.radioAseoOptimoPatio to "BJ109",
        R.id.radioAseoRegularPatio to "BR109",
        R.id.radioMalezaEscazaPatio to "BJ110",
        R.id.radioMalezaAbundPatio to "BR110",

        // Spinners
        R.id.spinnerPorcelanaIL480 to "L13",
        R.id.spinnerPorcelanaIL432 to "Q13",
        R.id.spinnerPorcelanaIT442 to "V13",
        R.id.spinnerPorcelanaIT452 to "AA13",
        R.id.spinnerConectoresIL480 to "L14",
        R.id.spinnerConectoresIL432 to "Q14",
        R.id.spinnerConectoresIT442 to "V14",
        R.id.spinnerConectoresIT452 to "AA14",
        R.id.spinnerSF6IL480 to "L15",
        R.id.spinnerSF6IL432 to "Q15",
        R.id.spinnerSF6IT442 to "V15",
        R.id.spinnerSF6IT452 to "AA15",
        R.id.spinnerBornerasIL480 to "L16",
        R.id.spinnerBornerasIL432 to "Q16",
        R.id.spinnerBornerasIT442 to "V16",
        R.id.spinnerBornerasIT452 to "AA16",
        R.id.spinnerCableadoIL480 to "L17",
        R.id.spinnerCableadoIL432 to "Q17",
        R.id.spinnerCableadoIT442 to "V17",
        R.id.spinnerCableadoIT452 to "AA17",
        R.id.spinnerBreakerIL480 to "L18",
        R.id.spinnerBreakerIL432 to "Q18",
        R.id.spinnerBreakerIT442 to "V18",
        R.id.spinnerBreakerIT452 to "AA18",
        R.id.spinnerIluminacionIL480 to "L19",
        R.id.spinnerIluminacionIL432 to "Q19",
        R.id.spinnerIluminacionIT442 to "V19",
        R.id.spinnerIluminacionIT452 to "AA19",
        R.id.spinnerLimpiezaIL480 to "L20",
        R.id.spinnerLimpiezaIL432 to "Q20",
        R.id.spinnerLimpiezaIT442 to "V20",
        R.id.spinnerLimpiezaIT452 to "AA20",
        R.id.spinnerMandosIL480 to "L21",
        R.id.spinnerMandosIL432 to "Q21",
        R.id.spinnerMandosIT442 to "V21",
        R.id.spinnerMandosIT452 to "AA21",
        R.id.spinnerPilotosIL480 to "L22",
        R.id.spinnerPilotosIL432 to "Q22",
        R.id.spinnerPilotosIT442 to "V22",
        R.id.spinnerPilotosIT452 to "AA22",
        R.id.spinnerMecanicoIL480 to "L23",
        R.id.spinnerMecanicoIL432 to "Q23",
        R.id.spinnerMecanicoIT442 to "V23",
        R.id.spinnerMecanicoIT452 to "AA23",
        R.id.spinnerGabControlIL480 to "L24",
        R.id.spinnerGabControlIL432 to "Q24",
        R.id.spinnerGabControlIT442 to "V24",
        R.id.spinnerGabControlIT452 to "AA24",
        R.id.spinnerAisladoresIL480 to "L25",
        R.id.spinnerAisladoresIL432 to "Q25",
        R.id.spinnerAisladoresIT442 to "V25",
        R.id.spinnerAisladoresIT452 to "AA25",
        R.id.spinnerTierraIL480 to "L26",
        R.id.spinnerTierraIL432 to "Q26",
        R.id.spinnerTierraIT442 to "V26",
        R.id.spinnerTierraIT452 to "AA26",
        R.id.spinnerDPSIL480 to "L27",
        R.id.spinnerDPSIL432 to "Q27",
        R.id.spinnerDPSIT442 to "V27",
        R.id.spinnerDPSIT452 to "AA27",
        R.id.spinnerConectoresSL819 to "K31",
        R.id.spinnerConectoresSL839 to "Q31",
        R.id.spinnerConectoresSL427 to "W31",
        R.id.spinnerConectoresSL433 to "AC31",
        R.id.spinnerConectoresSL452 to "AI31",
        R.id.spinnerConectoresSL442 to "AO31",
        R.id.spinnerPorcelanaSL819 to "K32",
        R.id.spinnerPorcelanaSL839 to "Q32",
        R.id.spinnerPorcelanaSL427 to "W32",
        R.id.spinnerPorcelanaSL433 to "AC32",
        R.id.spinnerPorcelanaSL452 to "AI32",
        R.id.spinnerPorcelanaSL442 to "AO32",
        R.id.spinnerMecanismoSL819 to "K33",
        R.id.spinnerMecanismoSL839 to "Q33",
        R.id.spinnerMecanismoSL427 to "W33",
        R.id.spinnerMecanismoSL433 to "AC33",
        R.id.spinnerMecanismoSL452 to "AI33",
        R.id.spinnerMecanismoSL442 to "AO33",
        R.id.spinnerAccionamientoSL819 to "K34",
        R.id.spinnerAccionamientoSL839 to "Q34",
        R.id.spinnerAccionamientoSL427 to "W34",
        R.id.spinnerAccionamientoSL433 to "AC34",
        R.id.spinnerAccionamientoSL452 to "AI34",
        R.id.spinnerAccionamientoSL442 to "AO34",
        R.id.spinnerGabControlSL819 to "K35",
        R.id.spinnerGabControlSL839 to "Q35",
        R.id.spinnerGabControlSL427 to "W35",
        R.id.spinnerGabControlSL433 to "AC35",
        R.id.spinnerGabControlSL452 to "AI35",
        R.id.spinnerGabControlSL442 to "AO35",
        R.id.spinnerAisladoresSL819 to "K36",
        R.id.spinnerAisladoresSL839 to "Q36",
        R.id.spinnerAisladoresSL427 to "W36",
        R.id.spinnerAisladoresSL433 to "AC36",
        R.id.spinnerAisladoresSL452 to "AI36",
        R.id.spinnerAisladoresSL442 to "AO36",
        R.id.spinnerPuestaTierraSL819 to "K37",
        R.id.spinnerPuestaTierraSL839 to "Q37",
        R.id.spinnerPuestaTierraSL427 to "W37",
        R.id.spinnerPuestaTierraSL433 to "AC37",
        R.id.spinnerPuestaTierraSL452 to "AI37",
        R.id.spinnerPuestaTierraSL442 to "AO37",
        R.id.spinnerConectoresTI452 to "I42",
        R.id.spinnerConectoresTI432 to "N42",
        R.id.spinnerConectoresTI480 to "S42",
        R.id.spinnerConectoresTI442 to "X42",
        R.id.spinnerConectoresTU480 to "AC42",
        R.id.spinnerConectoresTU432 to "AH42",
        R.id.spinnerConectoresFP432 to "AM42",
        R.id.spinnerConectoresFP480 to "AQ42",
        R.id.spinnerPorcelanaTI452 to "I43",
        R.id.spinnerPorcelanaTI432 to "N43",
        R.id.spinnerPorcelanaTI480 to "S43",
        R.id.spinnerPorcelanaTI442 to "X43",
        R.id.spinnerPorcelanaTU480 to "AC43",
        R.id.spinnerPorcelanaTU432 to "AH43",
        R.id.spinnerPorcelanaFP432 to "AM43",
        R.id.spinnerPorcelanaFP480 to "AQ43",
        R.id.spinnerAgrupamientoTI452 to "I44",
        R.id.spinnerAgrupamientoTI432 to "N44",
        R.id.spinnerAgrupamientoTI480 to "S44",
        R.id.spinnerAgrupamientoTI442 to "X44",
        R.id.spinnerAgrupamientoTU480 to "AC44",
        R.id.spinnerAgrupamientoTU432 to "AH44",
        R.id.spinnerAgrupamientoFP432 to "AM44",
        R.id.spinnerAgrupamientoFP480 to "AQ44",
        R.id.spinnerLimpiezaTI452 to "I45",
        R.id.spinnerLimpiezaTI432 to "N45",
        R.id.spinnerLimpiezaTI480 to "S45",
        R.id.spinnerLimpiezaTI442 to "X45",
        R.id.spinnerLimpiezaTU480 to "AC45",
        R.id.spinnerLimpiezaTU432 to "AH45",
        R.id.spinnerLimpiezaFP432 to "AM45",
        R.id.spinnerLimpiezaFP480 to "AQ45",
        R.id.spinnerCableadoTI452 to "I46",
        R.id.spinnerCableadoTI432 to "N46",
        R.id.spinnerCableadoTI480 to "S46",
        R.id.spinnerCableadoTI442 to "X46",
        R.id.spinnerCableadoTU480 to "AC46",
        R.id.spinnerCableadoTU432 to "AH46",
        R.id.spinnerCableadoFP432 to "AM46",
        R.id.spinnerCableadoFP480 to "AQ46",
        R.id.spinnerPuestaTierraTI452 to "I47",
        R.id.spinnerPuestaTierraTI432 to "N47",
        R.id.spinnerPuestaTierraTI480 to "S47",
        R.id.spinnerPuestaTierraTI442 to "X47",
        R.id.spinnerPuestaTierraTU480 to "AC47",
        R.id.spinnerPuestaTierraTU432 to "AH47",
        R.id.spinnerPuestaTierraFP432 to "AM47",
        R.id.spinnerPuestaTierraFP480 to "AQ47",
        R.id.spinnerConectoresT1 to "R51",
        R.id.spinnerConectoresT2 to "AB51",
        R.id.spinnerBujesAltaT1 to "R52",
        R.id.spinnerBujesAltaT2 to "AB52",
        R.id.spinnerBujesBajaT1 to "R53",
        R.id.spinnerBujesBajaT2 to "AB53",
        R.id.spinnerTermometroAceiteT1 to "R54",
        R.id.spinnerTermometroAceiteT2 to "AB54",
        R.id.spinnerTermometroDevanadoT1 to "R55",
        R.id.spinnerTermometroDevanadoT2 to "AB55",
        R.id.spinnerCablePotenciaT1 to "R56",
        R.id.spinnerCablePotenciaT2 to "AB56",
        R.id.spinnerBreakerT1 to "BA51",
        R.id.spinnerBreakerT2 to "BK51",
        R.id.spinnerBorneaT1 to "BA52",
        R.id.spinnerBorneaT2 to "BK52",
        R.id.spinnerCableadoT1 to "BA53",
        R.id.spinnerCableadoT2 to "BK53",
        R.id.spinnerIluminacionT1 to "BA54",
        R.id.spinnerIluminacionT2 to "BK54",
        R.id.spinnerLimpiezaT1 to "BA55",
        R.id.spinnerLimpiezaT2 to "BK55",
        R.id.spinnerMandosT1 to "BA56",
        R.id.spinnerMandosT2 to "BK56",
        R.id.spinnerPorcelanaOT11 to "H82",
        R.id.spinnerPorcelanaO11 to "L82",
        R.id.spinnerPorcelanaG11 to "P82",
        R.id.spinnerConectoresOT11 to "H83",
        R.id.spinnerConectoresO11 to "L83",
        R.id.spinnerConectoresG11 to "P83",
        R.id.spinnerPresionSF6OT11 to "H84",
        R.id.spinnerPresionSF6O11 to "L84",
        R.id.spinnerPresionSF6G11 to "P84",
        R.id.spinnerBornerasOT11 to "H85",
        R.id.spinnerBornerasO11 to "L85",
        R.id.spinnerBornerasG11 to "P85",
        R.id.spinnerCableadoOT11 to "H86",
        R.id.spinnerCableadoO11 to "L86",
        R.id.spinnerCableadoG11 to "P86",
        R.id.spinnerBreakerOT11 to "H87",
        R.id.spinnerBreakerO11 to "L87",
        R.id.spinnerBreakerG11 to "P87",
        R.id.spinnerIluminacionOT11 to "H88",
        R.id.spinnerIluminacionO11 to "L88",
        R.id.spinnerIluminacionG11 to "P88",
        R.id.spinnerLimpiezaOT11 to "H89",
        R.id.spinnerLimpiezaO11 to "L89",
        R.id.spinnerLimpiezaG11 to "P89",
        R.id.spinnerMandosOT11 to "H90",
        R.id.spinnerMandosO11 to "L90",
        R.id.spinnerMandosG11 to "P90",
        R.id.spinnerPilotosOT11 to "AB82",
        R.id.spinnerPilotosO11 to "AF82",
        R.id.spinnerPilotosG11 to "AJ82",
        R.id.spinnerStmaMecanicoOT11 to "AB83",
        R.id.spinnerStmaMecanicoO11 to "AF83",
        R.id.spinnerStmaMecanicoG11 to "AJ83",
        R.id.spinnerGabControlOT11 to "AB84",
        R.id.spinnerGabControlO11 to "AF84",
        R.id.spinnerGabControlG11 to "AJ84",
        R.id.spinnerAisladoresOT11 to "AB85",
        R.id.spinnerAisladoresO11 to "AF85",
        R.id.spinnerAisladoresG11 to "AJ85",
        R.id.spinnerPuestaTierraOT11 to "AB86",
        R.id.spinnerPuestaTierraO11 to "AF86",
        R.id.spinnerPuestaTierraG11 to "AJ86",
        R.id.spinnerPresNomSF6OT11 to "AB87",
        R.id.spinnerPresNomSF6O11 to "AF87",
        R.id.spinnerPresNomSF6G11 to "AJ87",
        R.id.spinnerPresSF6LeidaOT11 to "AB88",
        R.id.spinnerPresSF6LeidaO11 to "AF88",
        R.id.spinnerPresSF6LeidaG11 to "AJ88",
        R.id.spinnerNumOperacionesOT11 to "AB89",
        R.id.spinnerNumOperacionesO11 to "AF89",
        R.id.spinnerNumOperacionesG11 to "AJ89",
        R.id.spinnerConectoresSLG11 to "AU82",
        R.id.spinnerConectoresSBG11 to "AY82",
        R.id.spinnerConectoresOT11Corr to "BC82",
        R.id.spinnerConectoresG11Corr to "BH82",
        R.id.spinnerConectoresOT11Tens to "BM82",
        R.id.spinnerPorcelanaSLG11 to "AU83",
        R.id.spinnerPorcelanaSBG11 to "AY83",
        R.id.spinnerPorcelanaOT11Corr to "BC83",
        R.id.spinnerPorcelanaG11Corr to "BH83",
        R.id.spinnerPorcelanaOT11Tens to "BM83",
        R.id.spinnerMecanismoSLG11 to "AU84",
        R.id.spinnerMecanismoSBG11 to "AY84",
        R.id.spinnerMecanismoOT11Corr to "BC84",
        R.id.spinnerMecanismoG11Corr to "BH84",
        R.id.spinnerMecanismoOT11Tens to "BM84",
        R.id.spinnerAccionamientoSLG11 to "AU85",
        R.id.spinnerAccionamientoSBG11 to "AY85",
        R.id.spinnerAccionamientoOT11Corr to "BC85",
        R.id.spinnerAccionamientoG11Corr to "BH85",
        R.id.spinnerAccionamientoOT11Tens to "BM85",
        R.id.spinnerGabControlSLG11 to "AU86",
        R.id.spinnerGabControlSBG11 to "AY86",
        R.id.spinnerGabControlOT11Corr to "BC86",
        R.id.spinnerGabControlG11Corr to "BH86",
        R.id.spinnerGabControlOT11Tens to "BM86",
        R.id.spinnerAisladoresSLG11 to "AU87",
        R.id.spinnerAisladoresSBG11 to "AY87",
        R.id.spinnerAisladoresOT11Corr to "BC87",
        R.id.spinnerAisladoresG11Corr to "BH87",
        R.id.spinnerAisladoresOT11Tens to "BM87",
        R.id.spinnerPuestaTierraSLG11 to "AU88",
        R.id.spinnerPuestaTierraSBG11 to "AY88",
        R.id.spinnerPuestaTierraOT11Corr to "BC88",
        R.id.spinnerPuestaTierraG11Corr to "BH88",
        R.id.spinnerPuestaTierraOT11Tens to "BM88",
        R.id.spinnerRelesProteccion to "L96",
        R.id.spinnerEquiposMedida to "L97",
        R.id.spinnerMandos to "L98",
        R.id.spinnerSenializaciones to "L99",
        R.id.spinnerBorneras to "L100",
        R.id.spinnerCableado to "L101",
        R.id.spinnerCablesPotencia to "L102",
        R.id.spinnerAisladoresCuchillas to "L103",
        R.id.spinnerBreaker to "AB96",
        R.id.spinnerIluminacionCeldas to "AB97",
        R.id.spinnerResortes to "AB98",
        R.id.spinnerRuidos to "AB99",
        R.id.spinnerPilotos to "AB100",
        R.id.spinnerLimpieza to "AB101",
        R.id.spinnerDpsLinea to "AB102",
        R.id.spinnerConectoresCuchillas to "AB103",

        )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.planta_tibu_contenedor)

        initViews()
        setupSpinners()
        setupListeners()
        cargarDatosDesdeExcel()
    }

    private fun initViews() {
        editTextOT = findViewById(R.id.editNumeroOT)
        editTextFecha = findViewById(R.id.editFecha)
        editTextHora = findViewById(R.id.editHora)
        editTextEjecuto = findViewById(R.id.editEjecuto)
        btnGuardar = findViewById(R.id.btnGuardar)
        editObservaciones = findViewById(R.id.editObservaciones)
        btnFirmar = findViewById(R.id.btnFirmar)
        imageViewFirma = findViewById(R.id.imageViewFirma)


        // Prevenir entrada manual en campos de fecha y hora
        editTextFecha.keyListener = null
        editTextHora.keyListener = null
    }

    private fun setupSpinners() {
        val adapter = object : ArrayAdapter<String>(
            this,
            android.R.layout.simple_spinner_item,
            spinnerOptions
        ) {
            override fun getView(position: Int, convertView: View?, parent: ViewGroup): View {
                // Vista cuando el spinner está cerrado
                val view = super.getView(position, convertView, parent).apply {
                    // Fondo blanco para el spinner cerrado
                    setBackgroundColor(Color.WHITE)
                }
                (view as? TextView)?.apply {
                    // Texto negro para el spinner cerrado
                    setTextColor(Color.BLACK)
                    // Opcional: ajustar tamaño y estilo del texto
                    textSize = 16f
                    setPadding(16, 16, 16, 16) // Padding para mejor visualización
                }
                return view
            }

            override fun getDropDownView(
                position: Int,
                convertView: View?,
                parent: ViewGroup
            ): View {
                // Vista para los elementos del dropdown
                val view = super.getDropDownView(position, convertView, parent).apply {
                    // Fondo blanco para los elementos del dropdown
                    setBackgroundColor(Color.WHITE)
                }
                (view as? TextView)?.apply {
                    // Texto negro para los elementos del dropdown
                    setTextColor(Color.BLACK)
                    // Opcional: ajustar tamaño y estilo del texto
                    textSize = 16f
                    setPadding(
                        32,
                        16,
                        16,
                        16
                    ) // Más padding a la izquierda para mejor visualización
                }
                return view
            }
        }

        // Estilo para el dropdown
        adapter.setDropDownViewResource(android.R.layout.simple_spinner_dropdown_item)

        // Aplicar a todos los spinners
        spinnerIds.forEach { spinnerId ->
            findViewById<Spinner>(spinnerId).apply {
                this.adapter = adapter
                // Fondo blanco para el spinner (vista principal)
                setBackgroundColor(Color.WHITE)
            }
        }
    }


    private fun setupListeners() {
        editTextFecha.setOnClickListener { showDatePickerDialog() }
        editTextHora.setOnClickListener { showTimePickerDialog() }
        btnFirmar.setOnClickListener {
            getContentFirma.launch("image/*")
        }


        btnGuardar.setOnClickListener {
            if (validateInputs()) {
                if (checkStoragePermission()) {
                    guardarEnExcel()
                }
            }
        }
    }


    private fun validateInputs(): Boolean {
        if (editTextOT.text.toString().trim().isEmpty()) {
            showError("Ingresa un número de OT")
            return false
        }
        if (editTextFecha.text.toString().trim().isEmpty()) {
            showError("Selecciona una fecha")
            return false
        }
        if (editTextHora.text.toString().trim().isEmpty()) {
            showError("Selecciona una hora")
            return false
        }
        if (editTextEjecuto.text.toString().trim().isEmpty()) {
            showError("Ingresa quien ejecutó")
            return false
        }
        return true
    }

    private fun showDatePickerDialog() {
        val c = Calendar.getInstance()
        DatePickerDialog(
            this,
            { _, year, monthOfYear, dayOfMonth ->
                editTextFecha.setText(
                    String.format(
                        "%02d/%02d/%04d",
                        dayOfMonth,
                        monthOfYear + 1,
                        year
                    )
                )
            },
            c.get(Calendar.YEAR), c.get(Calendar.MONTH), c.get(Calendar.DAY_OF_MONTH)
        ).show()
    }

    private fun showTimePickerDialog() {
        val c = Calendar.getInstance()
        TimePickerDialog(
            this,
            { _, hourOfDay, minute ->
                val amPm = if (hourOfDay < 12) "AM" else "PM"
                val hourFormatted = if (hourOfDay % 12 == 0) 12 else hourOfDay % 12
                editTextHora.setText(String.format("%02d:%02d %s", hourFormatted, minute, amPm))
            },
            c.get(Calendar.HOUR_OF_DAY), c.get(Calendar.MINUTE), false
        ).show()
    }


// Similar para los RadioGroup de Conexionado y Alarmas

    private fun checkStoragePermission(): Boolean {
        return if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
            true
        } else {
            if (ContextCompat.checkSelfPermission(
                    this, Manifest.permission.WRITE_EXTERNAL_STORAGE
                ) != PackageManager.PERMISSION_GRANTED
            ) {
                ActivityCompat.requestPermissions(
                    this,
                    arrayOf(Manifest.permission.WRITE_EXTERNAL_STORAGE),
                    REQUEST_CODE_WRITE_EXTERNAL_STORAGE
                )
                false
            } else {
                true
            }
        }
    }

    override fun onRequestPermissionsResult(
        requestCode: Int,
        permissions: Array<out String>,
        grantResults: IntArray
    ) {
        super.onRequestPermissionsResult(requestCode, permissions, grantResults)
        if (requestCode == REQUEST_CODE_WRITE_EXTERNAL_STORAGE) {
            if (grantResults.isNotEmpty() && grantResults[0] == PackageManager.PERMISSION_GRANTED) {
                if (validateInputs()) {
                    guardarEnExcel()
                }
            } else {
                showError("Permiso de almacenamiento requerido")
            }
        }
    }

    private fun cargarDatosDesdeExcel() {
        try {
            assets.open(excelFileName).use { inputStream ->
                val workbook = XSSFWorkbook(inputStream)
                val sheet = workbook.getSheetAt(0)

                cellMapping.forEach { (viewId, cellRef) ->
                    try {
                        val cell = CellReference(cellRef)
                        val row = sheet.getRow(cell.row) ?: return@forEach
                        val excelCell = row.getCell(cell.col.toInt()) ?: return@forEach

                        val cellValue = when {
                            excelCell.cellType == CellType.STRING -> excelCell.stringCellValue
                            excelCell.cellType == CellType.NUMERIC -> excelCell.numericCellValue.toString()
                            else -> ""
                        }

                        when (viewId) {
                            in spinnerIds -> {
                                val spinner = findViewById<Spinner>(viewId)
                                val position = spinnerOptions.indexOfFirst { it == cellValue }
                                if (position >= 0) spinner.setSelection(position)
                            }

                            else -> {
                                val editText = findViewById<EditText>(viewId)
                                editText.setText(cellValue)
                            }

                        }
                    } catch (e: Exception) {
                        e.printStackTrace()
                    }
                }

                workbook.close()
            }
        } catch (e: Exception) {
            // No mostrar error si el archivo no existe aún
        }
    }

    private fun guardarEnExcel() {
        try {
            // 1. Verificar si el archivo existe en assets
            if (!assets.list("")?.contains(excelFileName)!!) {
                showError("Archivo Excel no encontrado en assets")
                return
            }

            // 2. Crear workbook desde assets
            val workbook = assets.open(excelFileName).use { XSSFWorkbook(it) }
            val sheet = workbook.getSheetAt(0) ?: throw Exception("Hoja no encontrada")

            // 3. Guardar datos principales en Excel
            cellMapping.forEach { (viewId, cellRef) ->
                try {
                    val ref = CellReference(cellRef)
                    val row = sheet.getRow(ref.row) ?: sheet.createRow(ref.row)
                    val cell = row.getCell(ref.col.toInt()) ?: row.createCell(ref.col.toInt())

                    when (viewId) {
                        R.id.editNumeroOT,
                        R.id.editFecha,
                        R.id.editHora,
                        R.id.editEjecuto,
                        R.id.editPresionLeidaIL480,
                        R.id.editManiobrasIL480,
                        R.id.editPresionLeidaIL432,
                        R.id.editManiobrasIL432,
                        R.id.editPresionLeidaIT442,
                        R.id.editManiobrasIT442,
                        R.id.editPresionLeidaIT452,
                        R.id.editManiobrasIT452,
                        R.id.editObservaciones,
                        R.id.editObservaciones2,
                        R.id.editFaseR_FP432,
                        R.id.editFaseS_FP432,
                        R.id.editFaseT_FP432,
                        R.id.editFaseR_FP480,
                        R.id.editFaseS_FP480,
                        R.id.editFaseT_FP480,
                        R.id.editObservaciones3,
                        R.id.editAceiteT1,
                        R.id.editATT1,
                        R.id.editBTT1,
                        R.id.editSilicaTrafoT1,
                        R.id.editSilicaCommT1,
                        R.id.editPosicionT1,
                        R.id.editManiobrasT1,
                        R.id.editContDescFaseR,
                        R.id.editContDescFaseS,
                        R.id.editContDescFaseT,
                        R.id.editObservaciones4,
                        R.id.editAceiteSiemens,
                        R.id.editATSiemens,
                        R.id.editBTSiemens,
                        R.id.editTrafoSiemens,
                        R.id.editCommSiemens,
                        R.id.editPosicionSiemens,
                        R.id.editNoManSiemens,
                        R.id.editContDesc2FaseR,
                        R.id.editContDesc2FaseS,
                        R.id.editContDesc2FaseT,
                        R.id.editObservaciones5,
                        R.id.editObservaciones6,
                        R.id.editTextVoltajeLeidoRect,
                        R.id.editTextVoltajeMedidoRect,
                        R.id.editTextCorrienteLeidaRect,
                        R.id.editTextCorrienteMedidaRect,
                        R.id.editObservaciones7,
                        R.id.editTextVoltajeBancoBatCuartoBateria,
                        R.id.editTextExtractorCuartoBateria,
                        R.id.editObservaciones8,
                        R.id.editTextVoltBateriaPlantaEmergencia,
                        R.id.editTextHorasTrabajoPlantaEmergencia,
                        R.id.editObservaciones9, -> {
                            val editText = findViewById<EditText>(viewId)
                            cell.setCellValue(editText.text.toString())
                        }

                        in spinnerIds -> {
                            val spinner = findViewById<Spinner>(viewId)
                            cell.setCellValue(spinner.selectedItem.toString())
                        }

                        R.id.imageViewFirma -> {
                            if (imageUriFirma != null) {
                                try {
                                    val inputStream = contentResolver.openInputStream(imageUriFirma!!)
                                    val bytes = inputStream?.readBytes()
                                    inputStream?.close()

                                    if (bytes != null) {
                                        // Guarda texto para referencia
                                        cell.setCellValue("")

                                        // Inserta imagen
                                        val pictureIdx = workbook.addPicture(bytes, Workbook.PICTURE_TYPE_PNG)
                                        val creationHelper = workbook.creationHelper
                                        val drawing = sheet.createDrawingPatriarch()

                                        val anchor = creationHelper.createClientAnchor()
                                        anchor.setCol1(cell.columnIndex)
                                        anchor.setRow1(cell.rowIndex)
                                        anchor.setCol2(cell.columnIndex + 15)
                                        anchor.setRow2(cell.rowIndex + 2)
                                        anchor.anchorType = ClientAnchor.AnchorType.MOVE_AND_RESIZE

                                        drawing.createPicture(anchor, pictureIdx)
                                    }
                                } catch (e: Exception) {
                                    e.printStackTrace()
                                }
                            }
                        }


                        R.id.radioCuba80,
                        R.id.radioCuba25,
                        R.id.radioCuba20,
                        R.id.radioOLTC80,
                        R.id.radioOLTC25,
                        R.id.radioOLTC20,
                        R.id.radioCuba80_2,
                        R.id.radioCuba25_2,
                        R.id.radioCuba20_2,
                        R.id.radioOLTC80_2,
                        R.id.radioOLTC25_2,
                        R.id.radioOLTC20_2,
                        R.id.radioAseoRectOptimo,
                        R.id.radioAseoRectRegular,
                        R.id.radioConexionadoRectOptimo,
                        R.id.radioConexionadoRectRegular,
                        R.id.radioAlarmasRectOptimo,
                        R.id.radioAlarmasRectRegular,
                        R.id.radioMedidasTensionRectOptimas,
                        R.id.radioMedidasTensionRectFueraServicio,
                        R.id.radioIluminacionOptimoCuartoBateria,
                        R.id.radioIluminacionRegularCuartoBateria,
                        R.id.radioAseoOptimoCuartoBateria,
                        R.id.radioAseoRegularCuartoBateria,
                        R.id.radioNivelAguaNormalCuartoBateria,
                        R.id.radioNivelAguaBajoCuartoBateria,
                        R.id.radioSulfatoBornesSiCuartoBateria,
                        R.id.radioSulfatoBornesNoCuartoBateria,
                        R.id.radioCargadorBateriasSiCuartoBateria,
                        R.id.radioCargadorBateriasNoCuartoBateria,
                        R.id.radioNivelAceiteNormalPlantaEmergencia,
                        R.id.radioNivelAceiteBajoPlantaEmergencia,
                        R.id.radioNivelAguaNormalPlantaEmergencia,
                        R.id.radioNivelAguaBajoPlantaEmergencia,
                        R.id.radioNivelCombustibleNormalPlantaEmergencia,
                        R.id.radioNivelCombustibleBajoPlantaEmergencia,
                        R.id.radioIluminacionOptimoPlantaEmergencia,
                        R.id.radioIluminacionRegularPlantaEmergencia,
                        R.id.radioAseoOptimoPlantaEmergencia,
                        R.id.radioAseoRegularPlantaEmergencia,
                        R.id.radioIluminacionOptimaPatio,
                        R.id.radioIluminacionRegularPatio,
                        R.id.radioLumDefectuosaSiPatio,
                        R.id.radioLumDefectuosaNoPatio,
                        R.id.radioAseoOptimoPatio,
                        R.id.radioAseoRegularPatio,
                        R.id.radioMalezaEscazaPatio,
                        R.id.radioMalezaAbundPatio,  -> {
                            val radioButton = findViewById<RadioButton>(viewId)
                            cell.setCellValue(if (radioButton.isChecked) "X" else "")
                        }
                    }

                } catch (e: Exception) {
                    e.printStackTrace()
                }
            }


            // Guardar datos extras (Número de OT, Fecha, Ejecutó) - Fuera del bucle
            val cellOTExtra = CellReference("M58")
            val rowOTExtra = sheet.getRow(cellOTExtra.row) ?: sheet.createRow(cellOTExtra.row)
            rowOTExtra.createCell(cellOTExtra.col.toInt()).setCellValue(editTextOT.text.toString())

            val cellFechaExtra = CellReference("AR58")
            val rowFechaExtra =
                sheet.getRow(cellFechaExtra.row) ?: sheet.createRow(cellFechaExtra.row)
            rowFechaExtra.createCell(cellFechaExtra.col.toInt())
                .setCellValue(editTextFecha.text.toString())

//            val cellHoraExtra = CellReference("BD60")
//            val rowHoraExtra =
//                sheet.getRow(cellHoraExtra.row) ?: sheet.createRow(cellHoraExtra.row)
//            rowHoraExtra.createCell(cellHoraExtra.col.toInt())
//                .setCellValue(editTextHora.text.toString())
//
//            val cellEjecutoExtra = CellReference("K61")
//            val rowEjecutoExtra =
//                sheet.getRow(cellEjecutoExtra.row) ?: sheet.createRow(cellEjecutoExtra.row)
//            rowEjecutoExtra.createCell(cellEjecutoExtra.col.toInt())
//                .setCellValue(editTextEjecuto.text.toString())

            // 4. Guardar el archivo
            guardarArchivoExcel(workbook)


        } catch (e: Exception) {
            showError("Error: ${e.localizedMessage}")
            e.printStackTrace()
        }
    }


    private fun guardarArchivoExcel(workbook: XSSFWorkbook) {
        try {
            if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                saveWithMediaStore(workbook)
            } else {
                saveWithFileApi(workbook)
            }
            workbook.close()
            showSuccess("Archivo guardado en Descargas")
        } catch (e: Exception) {
            throw Exception("Error al guardar archivo: ${e.localizedMessage}")
        }
    }

    private fun saveWithMediaStore(workbook: XSSFWorkbook) {
        try {
            val contentResolver = contentResolver


            // Crear nuevo archivo
            val contentValues = ContentValues().apply {
                put(MediaStore.MediaColumns.DISPLAY_NAME, excelFileName)
                put(
                    MediaStore.MediaColumns.MIME_TYPE,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS)
            }

            contentResolver.insert(MediaStore.Files.getContentUri("external"), contentValues)
                ?.let { uri ->
                    contentResolver.openOutputStream(uri)?.use { outputStream ->
                        workbook.write(outputStream)
                    }
                } ?: throw Exception("No se pudo crear el archivo")
        } catch (e: Exception) {
            throw Exception("Error MediaStore: ${e.localizedMessage}")
        }
    }

    private fun saveWithFileApi(workbook: XSSFWorkbook) {
        try {
            val downloadsDir =
                Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS)
            val excelFile = File(downloadsDir, excelFileName)

            // Eliminar archivo existente si hay
            if (excelFile.exists() && !excelFile.delete()) {
                throw Exception("No se pudo eliminar el archivo existente")
            }

            // Crear nuevo archivo
            FileOutputStream(excelFile).use { outputStream ->
                workbook.write(outputStream)
            }
        } catch (e: Exception) {
            throw Exception("Error File API: ${e.localizedMessage}")
        }
    }

    private fun showSuccess(message: String) {
        Toast.makeText(this, message, Toast.LENGTH_LONG).show()
    }

    private fun showError(message: String) {
        Toast.makeText(this, message, Toast.LENGTH_LONG).show()
    }


    override fun onBackPressed() {
        android.app.AlertDialog.Builder(this).apply {
            setTitle("¿Deseas regresar?")
            setMessage("Si no has guardado, se perderán los datos")
            setPositiveButton("Sí") { _, _ -> finish() }
            setNegativeButton("No") { dialog, _ -> dialog.dismiss() }
            show()
        }
    }
}