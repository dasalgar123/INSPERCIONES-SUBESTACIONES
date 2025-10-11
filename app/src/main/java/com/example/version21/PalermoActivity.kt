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

class PalermoActivity : AppCompatActivity() {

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


    private val excelFileName = "Palermo.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101


    // Opciones de los spinners
    private val spinnerOptions = arrayOf("√", "X", "P", "U", "N.A")

    // IDs de todos los spinners para las obciones
    private val spinnerIds = listOf(
        R.id.spinnerPorcelana,
        R.id.spinnerConectores,
        R.id.spinnerManometro,
        R.id.spinnerBorneras,
        R.id.spinnerCableado,
        R.id.spinnerBreaker,
        R.id.spinnerIluminacion,
        R.id.spinnerPresionSF6,
        R.id.spinnerLimpieza,
        R.id.spinnerMandos,
        R.id.spinnerPilotos,
        R.id.spinnerStmaMecanico,
        R.id.spinnerGabControl,
        R.id.spinnerPuestatierra,
        R.id.spinnerOperacion,
        R.id.spinnerConectoresSPAL,
        R.id.spinnerPorcelanaSPAL,
        R.id.spinnerCajaAgrupSPAL,
        R.id.spinnerMecanismoSPAL,
        R.id.spinnerAccionamientoSPAL,
        R.id.spinnerGabControlSPAL,
        R.id.spinnerAisladoresSPAL,
        R.id.spinnerPuestaTierraSPAL,
        R.id.spinnerConectoresTI,
        R.id.spinnerConectoresTU,
        R.id.spinnerPorcelanaTI,
        R.id.spinnerPorcelanaTU,
        R.id.spinnerCajaAgrupTI,
        R.id.spinnerCajaAgrupTU,
        R.id.spinnerLimpiezaTI,
        R.id.spinnerLimpiezaTU,
        R.id.spinnerCableadoTI,
        R.id.spinnerCableadoTU,
        R.id.spinnerPuestaTierraTI,
        R.id.spinnerPuestaTierraTU,
        R.id.spinnerAisladoresTI,
        R.id.spinnerAisladoresTU,
        R.id.spinnerPuestaTierra2TI,
        R.id.spinnerPuestaTierra2TU,
        R.id.spinnerEstadoFisicoTanqueP,
        R.id.spinnerEstadoFisicoGabineteP,
        R.id.spinnerBreakerP,
        R.id.spinnerDisplayP,
        R.id.spinnerAseoGabineteP,
        R.id.spinnerOpRemotaP,
        R.id.spinnerPruebaACP,
        R.id.spinnerPruebaDCP,
        R.id.spinnerEstadoFisicoTanqueB,
        R.id.spinnerEstadoFisicoGabineteB,
        R.id.spinnerBreakerB,
        R.id.spinnerDisplayB,
        R.id.spinnerAseoGabineteB,
        R.id.spinnerOpRemotaB,
        R.id.spinnerPruebaACB,
        R.id.spinnerPruebaDCB,
        R.id.spinnerConectoresTS,
        R.id.spinnerBujesAltaTS,
        R.id.spinnerBujesBajaTS,
        R.id.spinnerTermometroaceiteTS,
        R.id.spinnerTermometrodevanadoTS,
        R.id.spinnerCablepotenciaTS,
        R.id.spinnerVentiladoresTS,
        R.id.spinnerBreakeTS,
        R.id.spinnerBorneraTS,
        R.id.spinnerCableadoTS,
        R.id.spinnerIluminacionTS,
        R.id.spinnerLimpezaTS,
        R.id.spinnerMandosTS,
        R.id.spinnerRelesPalcppal,
        R.id.spinnerRelesPalcchin,
        R.id.spinnerRelesPalcboch,
        R.id.spinnerRelesPalcdonj,
        R.id.spinnerRelesPalcragon,
        R.id.spinnerMedidaPalcppal,
        R.id.spinnerMedidaPalcchin,
        R.id.spinnerMedidaPalcboch,
        R.id.spinnerMedidaPalcdonj,
        R.id.spinnerMedidaPalcragon,
        R.id.spinnerMandosPalcppal,
        R.id.spinnerMandosPalcchin,
        R.id.spinnerMandosPalcboch,
        R.id.spinnerMandosPalcdonj,
        R.id.spinnerMandosPalcragon,
        R.id.spinnerSenalesPalcppal,
        R.id.spinnerSenalesPalcchin,
        R.id.spinnerSenalesPalcboch,
        R.id.spinnerSenalesPalcdonj,
        R.id.spinnerSenalesPalcragon,
        R.id.spinnerBornerasPalcppal,
        R.id.spinnerBornerasPalcchin,
        R.id.spinnerBornerasPalcboch,
        R.id.spinnerBornerasPalcdonj,
        R.id.spinnerBornerasPalcragon,
        R.id.spinnerCableadoPalcppal,
        R.id.spinnerCableadoPalcchin,
        R.id.spinnerCableadoPalcboch,
        R.id.spinnerCableadoPalcdonj,
        R.id.spinnerCableadoPalcragon,
        R.id.spinnerPotenciaPalcppal,
        R.id.spinnerPotenciaPalcchin,
        R.id.spinnerPotenciaPalcboch,
        R.id.spinnerPotenciaPalcdonj,
        R.id.spinnerPotenciaPalcragon,
        R.id.spinnerAisladoresPalcppal,
        R.id.spinnerAisladoresPalcchin,
        R.id.spinnerAisladoresPalcboch,
        R.id.spinnerAisladoresPalcdonj,
        R.id.spinnerAisladoresPalcragon,
        R.id.spinnerBreakerPalcppal,
        R.id.spinnerBreakerPalcchin,
        R.id.spinnerBreakerPalcboch,
        R.id.spinnerBreakerPalcdonj,
        R.id.spinnerBreakerPalcragon,
        R.id.spinnerIluminacioncelPalcppal,
        R.id.spinnerIluminacioncelPalcchin,
        R.id.spinnerIluminacioncelPalcboch,
        R.id.spinnerIluminacioncelPalcdonj,
        R.id.spinnerIluminacioncelPalcragon,
        R.id.spinnerResortesPalcppal,
        R.id.spinnerResortesPalcchin,
        R.id.spinnerResortesPalcboch,
        R.id.spinnerResortesPalcdonj,
        R.id.spinnerResortesPalcragon,
        R.id.spinnerRuidosPalcppal,
        R.id.spinnerRuidosPalcchin,
        R.id.spinnerRuidosPalcboch,
        R.id.spinnerRuidosPalcdonj,
        R.id.spinnerRuidosPalcragon,
        R.id.spinnerPilotosPalcppal,
        R.id.spinnerPilotosPalcchin,
        R.id.spinnerPilotosPalcboch,
        R.id.spinnerPilotosPalcdonj,
        R.id.spinnerPilotosPalcragon,
        R.id.spinnerLimpiezaPalcppal,
        R.id.spinnerLimpiezaPalcchin,
        R.id.spinnerLimpiezaPalcboch,
        R.id.spinnerLimpiezaPalcdonj,
        R.id.spinnerLimpiezaPalcragon,
        R.id.spinnerDPSPalcppal,
        R.id.spinnerDPSPalcchin,
        R.id.spinnerDPSPalcboch,
        R.id.spinnerDPSPalcdonj,
        R.id.spinnerDPSPalcragon,
        R.id.spinnerConectoresPalcppal,
        R.id.spinnerConectoresPalcchin,
        R.id.spinnerConectoresPalcboch,
        R.id.spinnerConectoresPalcdonj,
        R.id.spinnerConectoresPalcragon,
        R.id.spinnerTanqueBochalema,
        R.id.spinnerGabineteBochalema,
        R.id.spinnerBreakersBochalema,
        R.id.spinnerDisplayBochalema,
        R.id.spinnerAseoBochalema,
        R.id.spinnerOpRemotaBochalema,
        R.id.spinnerPruebaAcBochalema,
        R.id.spinnerPruebaDcBochalema,
        R.id.spinnerTanqueDonjuana,
        R.id.spinnerGabineteDonjuana,
        R.id.spinnerBreakersDonjuana,
        R.id.spinnerDisplayDonjuana,
        R.id.spinnerAseoGabineteDonjuana,
        R.id.spinnerOpRemotaDonjuana,
        R.id.spinnerPruebaAcDonjuana,
        R.id.spinnerPruebaDcDonjuana,

        )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "J5",
        R.id.editFecha to "AP5",
        R.id.editHora to "BJ5",
        R.id.editEjecuto to "J6",
        R.id.editTextnoManiobras to "Y20",
        R.id.editTextnoManiobrasP to "P35",
        R.id.editTextnoManiobrasB to "AL35",
        R.id.editObservaciones to "AS25",
        R.id.editTextColorSGTS to "BD37",
        R.id.editTextTemperaturaAceiteTS to "BD39",
        R.id.editTextTemperaturaDevanadoTS to "BD41",
        R.id.editObservaciones2 to "A45",
        R.id.editObservaciones3 to "AY53",
        R.id.editObservaciones4 to "AY69",
        R.id.editTextNoManiobrasBochalema to "S89",
        R.id.editTextNoManiobrasDonjuana to "AR89",
        R.id.editObservaciones5 to "AY79",
        R.id.editVoltajeleido to "P97",
        R.id.editVoltajeMedido to "AD97",
        R.id.editCorrienteleida to "P98",
        R.id.editCorrientemedida to "AD98",
        R.id.editObservaciones6 to "A100",
        R.id.editVoltajeBancoBat to "AZ98",
        R.id.editExtractor to "BQ98",
        R.id.editObservaciones7 to "AK100",
        R.id.editVoltBateriaEmergencia to "P110",
        R.id.editHorasTrabajoEmergencia to "AH110",
        R.id.editObservaciones8 to "A112",
        R.id.editObservaciones9 to "AK113",
        R.id.editRevisado to "J119",
        R.id.editCargo to "J120",
        R.id.imageViewFirma to "K116",

        //Radio Buttons
        R.id.radioCuba20 to "BJ42",
        R.id.radioCuba25 to "BJ40",
        R.id.radioCuba80 to "BJ38",
        R.id.radioAseoOptimo to "W93",
        R.id.radioAseoRegular to "AG93",
        R.id.radioConexionadoOptimoBattery to "W94",
        R.id.radioConexionadoRegularBattery to "AG94",
        R.id.radioAlarmasOptimoBattery to "W95",
        R.id.radioAlarmasRegularBattery to "AG95",
        R.id.radioMedidastensionOptimas to "W96",
        R.id.radioMedidastensionFueraServ to "AG96",
        R.id.radioIluminationOptimo to "BG93",
        R.id.radioIluminationRegular to "BQ93",
        R.id.radioAseoOptimoBattery to "BG94",
        R.id.radioAseoRegularBattery to "BQ94",
        R.id.radioNivelAguaNormal to "BG95",
        R.id.radioNivelAguaBajo to "BQ95",
        R.id.radioSulfatoBornesSi to "BG96",
        R.id.radioSulfatoBornesNo to "BQ96",
        R.id.radioCargadorbateriaSi to "BG97",
        R.id.radioCargadorbateriaNo to "BQ97",
        R.id.radioAceiteNormal to "X105",
        R.id.radioAceiteBajo to "AH105",
        R.id.radioAguaNormal to "X106",
        R.id.radioAguaBajo to "AH106",
        R.id.radioCombustibleNormal to "X107",
        R.id.radioCombustibleBajo to "AH107",
        R.id.radioIluminacionOptimaEmergencia to "X108",
        R.id.radioIluminacionRegularEmergencia to "AH108",
        R.id.radioAseoOptimoEmergencia to "X109",
        R.id.radioAseoRegularEmergencia to "AH109",
        R.id.radioIluminacionOptimoPatio to "BF105",
        R.id.radioIluminacionRegularPatio to "BQ105",
        R.id.radioLumDefectuosasSi to "BF106",
        R.id.radioLumDefectuosasNo to "BQ106",
        R.id.radioAseoOptimoPatio to "BF107",
        R.id.radioAseoRegularPatio to "BQ107",
        R.id.radioMalezaEscaza to "BF108",
        R.id.radioMalezaAbundante to "BQ108",
        R.id.radioTapasOptimo to "BF109",
        R.id.radioTapasMalEstado to "BQ109",
        R.id.radioExtintoresOptimo to "BF110",
        R.id.radioExtintoresMalEstado to "BQ110",
        R.id.radioAhuyentadorOptimo to "BF11",
        R.id.radioAhuyentadorMalEstado to "BQ11",


        // Spinners
        R.id.spinnerPorcelana to "K13",
        R.id.spinnerConectores to "K14",
        R.id.spinnerManometro to "K15",
        R.id.spinnerBorneras to "K16",
        R.id.spinnerCableado to "K17",
        R.id.spinnerBreaker to "K18",
        R.id.spinnerIluminacion to "K19",
        R.id.spinnerPresionSF6 to "K20",
        R.id.spinnerLimpieza to "Y13",
        R.id.spinnerMandos to "Y14",
        R.id.spinnerPilotos to "Y15",
        R.id.spinnerStmaMecanico to "Y16",
        R.id.spinnerGabControl to "Y17",
        R.id.spinnerPuestatierra to "Y18",
        R.id.spinnerOperacion to "Y19",
        R.id.spinnerConectoresSPAL to "AO14",
        R.id.spinnerPorcelanaSPAL to "AO15",
        R.id.spinnerCajaAgrupSPAL to "AO16",
        R.id.spinnerMecanismoSPAL to "AO17",
        R.id.spinnerAccionamientoSPAL to "AO18",
        R.id.spinnerGabControlSPAL to "AO19",
        R.id.spinnerAisladoresSPAL to "AO20",
        R.id.spinnerPuestaTierraSPAL to "AO21",
        R.id.spinnerConectoresTI to "BG14",
        R.id.spinnerConectoresTU to "BN14",
        R.id.spinnerPorcelanaTI to "BG15",
        R.id.spinnerPorcelanaTU to "BN15",
        R.id.spinnerCajaAgrupTI to "BG16",
        R.id.spinnerCajaAgrupTU to "BN16",
        R.id.spinnerLimpiezaTI to "BG17",
        R.id.spinnerLimpiezaTU to "BN17",
        R.id.spinnerCableadoTI to "BG18",
        R.id.spinnerCableadoTU to "BN18",
        R.id.spinnerPuestaTierraTI to "BG19",
        R.id.spinnerPuestaTierraTU to "BN19",
        R.id.spinnerAisladoresTI to "BG20",
        R.id.spinnerAisladoresTU to "BN20",
        R.id.spinnerPuestaTierra2TI to "BG21",
        R.id.spinnerPuestaTierra2TU to "BN21",
        R.id.spinnerEstadoFisicoTanqueP to "P27",
        R.id.spinnerEstadoFisicoGabineteP to "P28",
        R.id.spinnerBreakerP to "P29",
        R.id.spinnerDisplayP to "P30",
        R.id.spinnerAseoGabineteP to "P31",
        R.id.spinnerOpRemotaP to "P32",
        R.id.spinnerPruebaACP to "P33",
        R.id.spinnerPruebaDCP to "P34",
        R.id.spinnerEstadoFisicoTanqueB to "AL27",
        R.id.spinnerEstadoFisicoGabineteB to "AL28",
        R.id.spinnerBreakerB to "AL29",
        R.id.spinnerDisplayB to "AL30",
        R.id.spinnerAseoGabineteB to "AL31",
        R.id.spinnerOpRemotaB to "AL32",
        R.id.spinnerPruebaACB to "AL33",
        R.id.spinnerPruebaDCB to "AL34",
        R.id.spinnerConectoresTS to "AC37",
        R.id.spinnerBujesAltaTS to "AC38",
        R.id.spinnerBujesBajaTS to "AC39",
        R.id.spinnerTermometroaceiteTS to "AC40",
        R.id.spinnerTermometrodevanadoTS to "AC41",
        R.id.spinnerCablepotenciaTS to "AC42",
        R.id.spinnerVentiladoresTS to "AC43",
        R.id.spinnerBreakeTS to "AS37",
        R.id.spinnerBorneraTS to "AS38",
        R.id.spinnerCableadoTS to "AS39",
        R.id.spinnerIluminacionTS to "AS40",
        R.id.spinnerLimpezaTS to "AS41",
        R.id.spinnerMandosTS to "AS42",
        R.id.spinnerRelesPalcppal to "K53",
        R.id.spinnerRelesPalcchin to "S53",
        R.id.spinnerRelesPalcboch to "AA53",
        R.id.spinnerRelesPalcdonj to "AI53",
        R.id.spinnerRelesPalcragon to "AQ53",
        R.id.spinnerMedidaPalcppal to "K54",
        R.id.spinnerMedidaPalcchin to "S54",
        R.id.spinnerMedidaPalcboch to "AA54",
        R.id.spinnerMedidaPalcdonj to "AI54",
        R.id.spinnerMedidaPalcragon to "AQ54",
        R.id.spinnerMandosPalcppal to "K55",
        R.id.spinnerMandosPalcchin to "S55",
        R.id.spinnerMandosPalcboch to "AA55",
        R.id.spinnerMandosPalcdonj to "AI55",
        R.id.spinnerMandosPalcragon to "AQ55",
        R.id.spinnerSenalesPalcppal to "K56",
        R.id.spinnerSenalesPalcchin to "S56",
        R.id.spinnerSenalesPalcboch to "AA56",
        R.id.spinnerSenalesPalcdonj to "AI56",
        R.id.spinnerSenalesPalcragon to "AQ56",
        R.id.spinnerBornerasPalcppal to "K57",
        R.id.spinnerBornerasPalcchin to "S57",
        R.id.spinnerBornerasPalcboch to "AA57",
        R.id.spinnerBornerasPalcdonj to "AI57",
        R.id.spinnerBornerasPalcragon to "AQ57",
        R.id.spinnerCableadoPalcppal to "K58",
        R.id.spinnerCableadoPalcchin to "S58",
        R.id.spinnerCableadoPalcboch to "AA58",
        R.id.spinnerCableadoPalcdonj  to "AI58",
        R.id.spinnerCableadoPalcragon to "AQ58",
        R.id.spinnerPotenciaPalcppal to "K59",
        R.id.spinnerPotenciaPalcchin to "S59",
        R.id.spinnerPotenciaPalcboch to "AA59",
        R.id.spinnerPotenciaPalcdonj to "AI59",
        R.id.spinnerPotenciaPalcragon to "AQ59",
        R.id.spinnerAisladoresPalcppal to "K60",
        R.id.spinnerAisladoresPalcchin to "S60",
        R.id.spinnerAisladoresPalcboch to "AA60",
        R.id.spinnerAisladoresPalcdonj to "AI60",
        R.id.spinnerAisladoresPalcragon to "AQ60",
        R.id.spinnerBreakerPalcppal to "K69",
        R.id.spinnerBreakerPalcchin to "S69",
        R.id.spinnerBreakerPalcboch to "AA69",
        R.id.spinnerBreakerPalcdonj to "AI69",
        R.id.spinnerBreakerPalcragon to "AQ69",
        R.id.spinnerIluminacioncelPalcppal to "K70",
        R.id.spinnerIluminacioncelPalcchin to "S70",
        R.id.spinnerIluminacioncelPalcboch to "AA70",
        R.id.spinnerIluminacioncelPalcdonj to "AI70",
        R.id.spinnerIluminacioncelPalcragon to "AQ70",
        R.id.spinnerResortesPalcppal to "K71",
        R.id.spinnerResortesPalcchin to "S71",
        R.id.spinnerResortesPalcboch to "AA71",
        R.id.spinnerResortesPalcdonj to "AI71",
        R.id.spinnerResortesPalcragon to "AQ71",
        R.id.spinnerRuidosPalcppal to "K72",
        R.id.spinnerRuidosPalcchin to "S72",
        R.id.spinnerRuidosPalcboch to "AA72",
        R.id.spinnerRuidosPalcdonj to "AI72",
        R.id.spinnerRuidosPalcragon to "AQ72",
        R.id.spinnerPilotosPalcppal to "K73",
        R.id.spinnerPilotosPalcchin to "S73",
        R.id.spinnerPilotosPalcboch to "AA73",
        R.id.spinnerPilotosPalcdonj to "AI73",
        R.id.spinnerPilotosPalcragon to "AQ73",
        R.id.spinnerLimpiezaPalcppal to "K74",
        R.id.spinnerLimpiezaPalcchin to "S74",
        R.id.spinnerLimpiezaPalcboch to "AA74",
        R.id.spinnerLimpiezaPalcdonj to "AI74",
        R.id.spinnerLimpiezaPalcragon to "AQ74",
        R.id.spinnerDPSPalcppal to "K75",
        R.id.spinnerDPSPalcchin to "S75",
        R.id.spinnerDPSPalcboch to "AA75",
        R.id.spinnerDPSPalcdonj to "AI75",
        R.id.spinnerDPSPalcragon to "AQ75",
        R.id.spinnerConectoresPalcppal to "K76",
        R.id.spinnerConectoresPalcchin to "S76",
        R.id.spinnerConectoresPalcboch to "AA76",
        R.id.spinnerConectoresPalcdonj to "AI76",
        R.id.spinnerConectoresPalcragon to "AQ76",
        R.id.spinnerTanqueBochalema to "S81",
        R.id.spinnerGabineteBochalema to "S82",
        R.id.spinnerBreakersBochalema to "S83",
        R.id.spinnerDisplayBochalema to "S84",
        R.id.spinnerAseoBochalema to "S85",
        R.id.spinnerOpRemotaBochalema to "S86",
        R.id.spinnerPruebaAcBochalema to "S87",
        R.id.spinnerPruebaDcBochalema to "S88",
        R.id.spinnerTanqueDonjuana to "AR81",
        R.id.spinnerGabineteDonjuana to "AR82",
        R.id.spinnerBreakersDonjuana to "AR83",
        R.id.spinnerDisplayDonjuana to "AR84",
        R.id.spinnerAseoGabineteDonjuana to "AR85",
        R.id.spinnerOpRemotaDonjuana to "AR86",
        R.id.spinnerPruebaAcDonjuana to "AR87",
        R.id.spinnerPruebaDcDonjuana to "AR88",

        )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.palermo)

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
                        R.id.editTextnoManiobras,
                        R.id.editTextnoManiobrasP,
                        R.id.editTextnoManiobrasB,
                        R.id.editObservaciones,
                        R.id.editTextColorSGTS,
                        R.id.editTextTemperaturaAceiteTS,
                        R.id.editTextTemperaturaDevanadoTS,
                        R.id.editObservaciones2,
                        R.id.editObservaciones3,
                        R.id.editObservaciones4,
                        R.id.editTextNoManiobrasBochalema,
                        R.id.editTextNoManiobrasDonjuana,
                        R.id.editObservaciones5,
                        R.id.editVoltajeleido,
                        R.id.editVoltajeMedido,
                        R.id.editCorrienteleida,
                        R.id.editCorrientemedida,
                        R.id.editObservaciones6,
                        R.id.editVoltajeBancoBat,
                        R.id.editExtractor,
                        R.id.editObservaciones7,
                        R.id.editVoltBateriaEmergencia,
                        R.id.editHorasTrabajoEmergencia,
                        R.id.editObservaciones8,
                        R.id.editObservaciones9,
                        R.id.editRevisado,
                        R.id.editCargo, -> {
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
                                        anchor.setRow2(cell.rowIndex + 3)
                                        anchor.anchorType = ClientAnchor.AnchorType.MOVE_AND_RESIZE

                                        drawing.createPicture(anchor, pictureIdx)
                                    }
                                } catch (e: Exception) {
                                    e.printStackTrace()
                                }
                            }
                        }


                        R.id.radioCuba20,
                        R.id.radioCuba25,
                        R.id.radioCuba80,
                        R.id.radioAseoOptimo,
                        R.id.radioAseoRegular,
                        R.id.radioConexionadoOptimoBattery,
                        R.id.radioConexionadoRegularBattery,
                        R.id.radioAlarmasOptimoBattery,
                        R.id.radioAlarmasRegularBattery,
                        R.id.radioMedidastensionOptimas,
                        R.id.radioMedidastensionFueraServ,
                        R.id.radioIluminationOptimo,
                        R.id.radioIluminationRegular,
                        R.id.radioAseoOptimoBattery,
                        R.id.radioAseoRegularBattery,
                        R.id.radioNivelAguaNormal,
                        R.id.radioNivelAguaBajo,
                        R.id.radioSulfatoBornesSi,
                        R.id.radioSulfatoBornesNo,
                        R.id.radioCargadorbateriaSi,
                        R.id.radioCargadorbateriaNo,
                        R.id.radioAceiteNormal,
                        R.id.radioAceiteBajo,
                        R.id.radioAguaNormal,
                        R.id.radioAguaBajo,
                        R.id.radioCombustibleNormal,
                        R.id.radioCombustibleBajo,
                        R.id.radioIluminacionOptimaEmergencia,
                        R.id.radioIluminacionRegularEmergencia,
                        R.id.radioAseoOptimoEmergencia,
                        R.id.radioAseoRegularEmergencia,
                        R.id.radioIluminacionOptimoPatio,
                        R.id.radioIluminacionRegularPatio,
                        R.id.radioLumDefectuosasSi,
                        R.id.radioLumDefectuosasNo,
                        R.id.radioAseoOptimoPatio,
                        R.id.radioAseoRegularPatio,
                        R.id.radioMalezaEscaza,
                        R.id.radioMalezaAbundante,
                        R.id.radioTapasOptimo,
                        R.id.radioTapasMalEstado,
                        R.id.radioExtintoresOptimo,
                        R.id.radioExtintoresMalEstado,
                        R.id.radioAhuyentadorOptimo,
                        R.id.radioAhuyentadorMalEstado, -> {
                            val radioButton = findViewById<RadioButton>(viewId)
                            cell.setCellValue(if (radioButton.isChecked) "X" else "")
                        }
                    }

                } catch (e: Exception) {
                    e.printStackTrace()
                }
            }


            // Guardar datos extras (Número de OT, Fecha, Ejecutó) - Fuera del bucle
                val cellOTExtra = CellReference("J62")
            val rowOTExtra = sheet.getRow(cellOTExtra.row) ?: sheet.createRow(cellOTExtra.row)
            rowOTExtra.createCell(cellOTExtra.col.toInt()).setCellValue(editTextOT.text.toString())

            val cellFechaExtra = CellReference("AP62")
            val rowFechaExtra =
                sheet.getRow(cellFechaExtra.row) ?: sheet.createRow(cellFechaExtra.row)
            rowFechaExtra.createCell(cellFechaExtra.col.toInt())
                .setCellValue(editTextFecha.text.toString())

            val cellHoraExtra = CellReference("BJ62")
            val rowHoraExtra =
                sheet.getRow(cellHoraExtra.row) ?: sheet.createRow(cellHoraExtra.row)
            rowHoraExtra.createCell(cellHoraExtra.col.toInt())
                .setCellValue(editTextHora.text.toString())

            val cellEjecutoExtra = CellReference("J63")
            val rowEjecutoExtra =
                sheet.getRow(cellEjecutoExtra.row) ?: sheet.createRow(cellEjecutoExtra.row)
            rowEjecutoExtra.createCell(cellEjecutoExtra.col.toInt())
                .setCellValue(editTextEjecuto.text.toString())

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