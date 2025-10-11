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

class MontecitosActivity : AppCompatActivity() {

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


    private val excelFileName = "Montecitos.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101


    // Opciones de los spinners
    private val spinnerOptions = arrayOf("√", "X", "P", "U", "N.A")

    // IDs de todos los spinners para las obciones
    private val spinnerIds = listOf(
        R.id.spinnerEstadoFisicoA,
        R.id.spinnerEstadoFisicoB,
        R.id.spinnerEstadoFisicoC,
        R.id.spinnerAisladoresA,
        R.id.spinnerAisladoresB,
        R.id.spinnerAisladoresC,
        R.id.spinnerConectoresA,
        R.id.spinnerConectoresB,
        R.id.spinnerConectoresC,
        R.id.spinnerEngancheA,
        R.id.spinnerEngancheB,
        R.id.spinnerEngancheC,
        R.id.spinnerConductorA,
        R.id.spinnerConductorB,
        R.id.spinnerConductorC,
        R.id.spinnerEstadoFisicoA_BUTC2,
        R.id.spinnerEstadoFisicoB_BUTC2,
        R.id.spinnerEstadoFisicoC_BUTC2,
        R.id.spinnerAisladoresA_BUTC2,
        R.id.spinnerAisladoresB_BUTC2,
        R.id.spinnerAisladoresC_BUTC2,
        R.id.spinnerConectoresA_BUTC2,
        R.id.spinnerConectoresB_BUTC2,
        R.id.spinnerConectoresC_BUTC2,
        R.id.spinnerConductorA_BUTC2,
        R.id.spinnerConductorB_BUTC2,
        R.id.spinnerConductorC_BUTC2,
        R.id.spinnerConexionA_BUTC2,
        R.id.spinnerConexionB_BUTC2,
        R.id.spinnerConexionC_BUTC2,
        R.id.spinnerConectoresA1,
        R.id.spinnerConectoresB2,
        R.id.spinnerConectoresC3,
        R.id.spinnerPorcelanaA,
        R.id.spinnerPorcelanaB,
        R.id.spinnerPorcelanaC,
        R.id.spinnerLimpiezaA,
        R.id.spinnerLimpiezaB,
        R.id.spinnerLimpiezaC,
        R.id.spinnerCableadoA,
        R.id.spinnerCableadoB,
        R.id.spinnerCableadoC,
        R.id.spinnerTierraA,
        R.id.spinnerTierraB,
        R.id.spinnerTierraC,
        R.id.spinnerConectoresA2,
        R.id.spinnerConectoresB3,
        R.id.spinnerConectoresC2,
        R.id.spinnerPorcelanaA2,
        R.id.spinnerPorcelanaB2,
        R.id.spinnerPorcelanaC2,
        R.id.spinnerLimpiezaA2,
        R.id.spinnerLimpiezaB2,
        R.id.spinnerLimpiezaC2,
        R.id.spinnerCableadoA2,
        R.id.spinnerCableadoB2,
        R.id.spinnerCableadoC2,
        R.id.spinnerTierraA2,
        R.id.spinnerTierraB2,
        R.id.spinnerTierraC2,
        R.id.spinnerConductoresPrimarios,
        R.id.spinnerConectores,
        R.id.spinnerBujesPrimarios,
        R.id.spinnerBujesSecundarios,
        R.id.spinnerSilicaGel,
        R.id.spinnerTermoAceite,
        R.id.spinnerTermoDevanado,
        R.id.spinnerConductoresSecundarios,
        R.id.spinnerGabinete,
        R.id.spinnerBreaker,
        R.id.spinnerBornera,
        R.id.spinnerCableado,
        R.id.spinnerIluminacion,
        R.id.spinnerLimpieza,
        R.id.spinnerMandos,
        R.id.spinnerDPS,
        R.id.spinnerEstadoSilicaGel,
        R.id.spinnerTanque,
        R.id.spinnerEntrada,
        R.id.spinnerSalida,
        R.id.spinnerDPSReconectador,
        R.id.spinnerTierra,
        R.id.spinnerOperaciones,
        R.id.spinnerHermeticidad,
        R.id.spinnerBreakerAC,
        R.id.spinnerBreakerBaterias,
        R.id.spinnerDPSVaristor,
        R.id.spinnerLimpiezaGabinete,
        R.id.spinnerSoporte,
        R.id.spinnerBaterias,
        R.id.spinnerDisplay,
        R.id.spinnerPruebaAC,
        R.id.spinnerPruebaDC,
        R.id.spinnerAvifauna,
        R.id.spinnerCablePotencia,
        R.id.spinnerCcMontecitosEstadoFisicoA,
        R.id.spinnerCcMontecitosEstadoFisicoB,
        R.id.spinnerCcMontecitosEstadoFisicoC,
        R.id.spinnerCcMontecitosAisladoresA,
        R.id.spinnerCcMontecitosAisladoresB,
        R.id.spinnerCcMontecitosAisladoresC,
        R.id.spinnerCcMontecitosConectoresA,
        R.id.spinnerCcMontecitosConectoresB,
        R.id.spinnerCcMontecitosConectoresC,
        R.id.spinnerCcMontecitosEngancheA,
        R.id.spinnerCcMontecitosEngancheB,
        R.id.spinnerCcMontecitosEngancheC,
        R.id.spinnerCcMontecitosConductorA,
        R.id.spinnerCcMontecitosConductorB,
        R.id.spinnerCcMontecitosConductorC,
        R.id.spinnerCcAeropuertoEstadoFisicoA,
        R.id.spinnerCcAeropuertoEstadoFisicoB,
        R.id.spinnerCcAeropuertoEstadoFisicoC,
        R.id.spinnerCcAeropuertoAisladoresA,
        R.id.spinnerCcAeropuertoAisladoresB,
        R.id.spinnerCcAeropuertoAisladoresC,
        R.id.spinnerCcAeropuertoConectoresA,
        R.id.spinnerCcAeropuertoConectoresB,
        R.id.spinnerCcAeropuertoConectoresC,
        R.id.spinnerCcAeropuertoEngancheA,
        R.id.spinnerCcAeropuertoEngancheB,
        R.id.spinnerCcAeropuertoEngancheC,
        R.id.spinnerCcAeropuertoConductorA,
        R.id.spinnerCcAeropuertoConductorB,
        R.id.spinnerCcAeropuertoConductorC,
        R.id.spinnerCcSantaInesEstadoFisicoA,
        R.id.spinnerCcSantaInesEstadoFisicoB,
        R.id.spinnerCcSantaInesEstadoFisicoC,
        R.id.spinnerCcSantaInesAisladoresA,
        R.id.spinnerCcSantaInesAisladoresB,
        R.id.spinnerCcSantaInesAisladoresC,
        R.id.spinnerCcSantaInesConectoresA,
        R.id.spinnerCcSantaInesConectoresB,
        R.id.spinnerCcSantaInesConectoresC,
        R.id.spinnerCcSantaInesEngancheA,
        R.id.spinnerCcSantaInesEngancheB,
        R.id.spinnerCcSantaInesEngancheC,
        R.id.spinnerCcSantaInesConductorA,
        R.id.spinnerCcSantaInesConductorB,
        R.id.spinnerCcSantaInesConductorC,
        R.id.spinnerTiRc229ConectoresA,
        R.id.spinnerTiRc229ConectoresB,
        R.id.spinnerTiRc229ConectoresC,
        R.id.spinnerTiRc229PorcelanaA,
        R.id.spinnerTiRc229PorcelanaB,
        R.id.spinnerTiRc229PorcelanaC,
        R.id.spinnerTiRc229LimpiezaA,
        R.id.spinnerTiRc229LimpiezaB,
        R.id.spinnerTiRc229LimpiezaC,
        R.id.spinnerTiRc229CableadoA,
        R.id.spinnerTiRc229CableadoB,
        R.id.spinnerTiRc229CableadoC,
        R.id.spinnerTiRc229TierraA,
        R.id.spinnerTiRc229TierraB,
        R.id.spinnerTiRc229TierraC,
        R.id.spinnerTuRc229ConectoresA,
        R.id.spinnerTuRc229ConectoresB,
        R.id.spinnerTuRc229ConectoresC,
        R.id.spinnerTuRc229PorcelanaA,
        R.id.spinnerTuRc229PorcelanaB,
        R.id.spinnerTuRc229PorcelanaC,
        R.id.spinnerTuRc229LimpiezaA,
        R.id.spinnerTuRc229LimpiezaB,
        R.id.spinnerTuRc229LimpiezaC,
        R.id.spinnerTuRc229CableadoA,
        R.id.spinnerTuRc229CableadoB,
        R.id.spinnerTuRc229CableadoC,
        R.id.spinnerTuRc229TierraA,
        R.id.spinnerTuRc229TierraB,
        R.id.spinnerTuRc229TierraC,
        R.id.spinnerFpSalidaEstadoMonte,
        R.id.spinnerFpSalidaEstadoAereo,
        R.id.spinnerFpSalidaEstadoSanta,
        R.id.spinnerFpSalidaAisladoresMonte,
        R.id.spinnerFpSalidaAisladoresAereo,
        R.id.spinnerFpSalidaAisladoresSanta,
        R.id.spinnerFpSalidaConectoresMonte,
        R.id.spinnerFpSalidaConectoresAereo,
        R.id.spinnerFpSalidaConectoresSanta,
        R.id.spinnerFpSalidaConductorMonte,
        R.id.spinnerFpSalidaConductorAereo,
        R.id.spinnerFpSalidaConductorSanta,
        R.id.spinnerFpSalidaConexionMonte,
        R.id.spinnerFpSalidaConexionAereo,
        R.id.spinnerFpSalidaConexionSanta,


        )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "J4",
        R.id.editFecha to "AN4",
        R.id.editHora to "BJ5",
        R.id.editEjecuto to "J5",
        R.id.editObservaciones to "AU9",
        R.id.editObservaciones2 to "AU16",
        R.id.editTextPrimR to "AR24",
        R.id.editTextSecR to "AW24",
        R.id.editTextPrimS to "AR25",
        R.id.editTextSecS to "AW25",
        R.id.editTextPrimT to "AR26",
        R.id.editTextSecT to "AW26",
        R.id.editTextAceite to "AM29",
        R.id.editTextAT to "AR29",
        R.id.editTextBT to "AW29",
        R.id.editTextColorGel to "BG25",
        R.id.editTextPosicionConmutador to "BB29",
        R.id.editObservaciones3 to "A32",
        R.id.editObservaciones4 to "BC38",
        R.id.editObservaciones5 to "K51",
        R.id.editObservaciones6 to "BD54",
        R.id.editObservaciones7 to "AN62",
        R.id.editECargo to "J77",
        R.id.imageViewFirma to "K73",


        //Radio Buttons
        R.id.radioCuba20 to "BS29",
        R.id.radioCuba25 to "BS27",
        R.id.radioCuba80 to "BS25",
        R.id.radioIluminacionOptima to "U62",
        R.id.radioIluminacionRegular to "AG62",
        R.id.radioAseoSi to "U63",
        R.id.radioAseoNo to "AG63",
        R.id.radioMalezaSi to "U64",
        R.id.radioMalezaNo to "AG64",
        R.id.radioTrituradoOptimo to "U65",
        R.id.radioTrituradoRegular to "AG65",
        R.id.radioEncerramientoOptimo to "U66",
        R.id.radioEncerramientoRegular to "AG66",
        R.id.radioCandadoOptimo to "U67",
        R.id.radioCandadoRegular to "AG67",
        R.id.radioAccesoVehicularOptimo to "U68",
        R.id.radioAccesoVehicularRegular to "AG68",
        R.id.radioZonaTransitoVehicularOptimo to "U69",
        R.id.radioZonaTransitoVehicularRegular to "AG69",
        R.id.radioCanalAguasLluviasOptimo to "U70",
        R.id.radioCanalAguasLluviasRegular to "AG70",
        R.id.radioCamaraVigilanciaOptimo to "U71",
        R.id.radioCamaraVigilanciaRegular to "AG71",



        // Spinners
        R.id.spinnerEstadoFisicoA to "M10",
        R.id.spinnerEstadoFisicoB to "Q10",
        R.id.spinnerEstadoFisicoC to "U10",
        R.id.spinnerAisladoresA to "M11",
        R.id.spinnerAisladoresB to "Q11",
        R.id.spinnerAisladoresC to "U11",
        R.id.spinnerConectoresA to "M12",
        R.id.spinnerConectoresB to "Q12",
        R.id.spinnerConectoresC to "U12",
        R.id.spinnerEngancheA to "M13",
        R.id.spinnerEngancheB to "Q13",
        R.id.spinnerEngancheC to "U13",
        R.id.spinnerConductorA to "M14",
        R.id.spinnerConductorB to "Q14",
        R.id.spinnerConductorC to "U14",
        R.id.spinnerEstadoFisicoA_BUTC2 to "AI10",
        R.id.spinnerEstadoFisicoB_BUTC2 to "AM10",
        R.id.spinnerEstadoFisicoC_BUTC2 to "AQ10",
        R.id.spinnerAisladoresA_BUTC2 to "AI11",
        R.id.spinnerAisladoresB_BUTC2 to "AM11",
        R.id.spinnerAisladoresC_BUTC2 to "AQ11",
        R.id.spinnerConectoresA_BUTC2 to "AI12",
        R.id.spinnerConectoresB_BUTC2 to "AM12",
        R.id.spinnerConectoresC_BUTC2 to "AQ12",
        R.id.spinnerConductorA_BUTC2 to "AI13",
        R.id.spinnerConductorB_BUTC2 to "AM13",
        R.id.spinnerConductorC_BUTC2 to "AQ13",
        R.id.spinnerConexionA_BUTC2 to "AI14",
        R.id.spinnerConexionB_BUTC2 to "AM14",
        R.id.spinnerConexionC_BUTC2 to "AQ14",
        R.id.spinnerConectoresA1 to "I17",
        R.id.spinnerConectoresB2 to "N17",
        R.id.spinnerConectoresC3 to "S17",
        R.id.spinnerPorcelanaA to "I18",
        R.id.spinnerPorcelanaB to "N18",
        R.id.spinnerPorcelanaC to "S18",
        R.id.spinnerLimpiezaA to "I19",
        R.id.spinnerLimpiezaB to "N19",
        R.id.spinnerLimpiezaC to "S19",
        R.id.spinnerCableadoA to "I20",
        R.id.spinnerCableadoB to "N20",
        R.id.spinnerCableadoC to "S20",
        R.id.spinnerTierraA to "I21",
        R.id.spinnerTierraB to "N21",
        R.id.spinnerTierraC to "S21",
        R.id.spinnerConectoresA2 to "AF17",
        R.id.spinnerConectoresB3 to "AK17",
        R.id.spinnerConectoresC2 to "AP17",
        R.id.spinnerPorcelanaA2 to "AF18",
        R.id.spinnerPorcelanaB2 to "AK18",
        R.id.spinnerPorcelanaC2 to "AP18",
        R.id.spinnerLimpiezaA2 to "AF19",
        R.id.spinnerLimpiezaB2 to "AK19",
        R.id.spinnerLimpiezaC2 to "AP19",
        R.id.spinnerCableadoA2 to "AF20",
        R.id.spinnerCableadoB2 to "AK20",
        R.id.spinnerCableadoC2 to "AP20",
        R.id.spinnerTierraA2 to "AF21",
        R.id.spinnerTierraB2 to "AK21",
        R.id.spinnerTierraC2 to "AP21",
        R.id.spinnerConductoresPrimarios to "M23",
        R.id.spinnerConectores to "M24",
        R.id.spinnerBujesPrimarios to "M25",
        R.id.spinnerBujesSecundarios to "M26",
        R.id.spinnerSilicaGel to "M27",
        R.id.spinnerTermoAceite to "M28",
        R.id.spinnerTermoDevanado to "M29",
        R.id.spinnerConductoresSecundarios to "M30",
        R.id.spinnerGabinete to "AF23",
        R.id.spinnerBreaker to "AF24",
        R.id.spinnerBornera to "AF25",
        R.id.spinnerCableado to "AF26",
        R.id.spinnerIluminacion to "AF27",
        R.id.spinnerLimpieza to "AF28",
        R.id.spinnerMandos to "AF29",
        R.id.spinnerDPS to "AF30",
        R.id.spinnerEstadoSilicaGel to "BB24",
        R.id.spinnerTanque to "R38",
        R.id.spinnerEntrada to "R39",
        R.id.spinnerSalida to "R40",
        R.id.spinnerDPSReconectador to "R41",
        R.id.spinnerTierra to "R42",
        R.id.spinnerOperaciones to "R43",
        R.id.spinnerHermeticidad to "AI38",
        R.id.spinnerBreakerAC to "AI39",
        R.id.spinnerBreakerBaterias to "AI40",
        R.id.spinnerDPSVaristor to "AI41",
        R.id.spinnerLimpiezaGabinete to "AI42",
        R.id.spinnerSoporte to "AI43",
        R.id.spinnerBaterias to "AX38",
        R.id.spinnerDisplay to "AX39",
        R.id.spinnerPruebaAC to "AX40",
        R.id.spinnerPruebaDC to "AX41",
        R.id.spinnerAvifauna to "AX42",
        R.id.spinnerCablePotencia to "AX43",
        R.id.spinnerCcMontecitosEstadoFisicoA to "M46",
        R.id.spinnerCcMontecitosEstadoFisicoB to "Q46",
        R.id.spinnerCcMontecitosEstadoFisicoC to "U46",
        R.id.spinnerCcMontecitosAisladoresA to "M47",
        R.id.spinnerCcMontecitosAisladoresB to "Q47",
        R.id.spinnerCcMontecitosAisladoresC to "U47",
        R.id.spinnerCcMontecitosConectoresA to "M48",
        R.id.spinnerCcMontecitosConectoresB to "Q48",
        R.id.spinnerCcMontecitosConectoresC to "U48",
        R.id.spinnerCcMontecitosEngancheA to "M49",
        R.id.spinnerCcMontecitosEngancheB to "Q49",
        R.id.spinnerCcMontecitosEngancheC to "U49",
        R.id.spinnerCcMontecitosConductorA to "M50",
        R.id.spinnerCcMontecitosConductorB to "Q50",
        R.id.spinnerCcMontecitosConductorC to "U50",
        R.id.spinnerCcAeropuertoEstadoFisicoA to "AK46",
        R.id.spinnerCcAeropuertoEstadoFisicoB to "AO46",
        R.id.spinnerCcAeropuertoEstadoFisicoC to "AS46",
        R.id.spinnerCcAeropuertoAisladoresA to "AK47",
        R.id.spinnerCcAeropuertoAisladoresB to "AO47",
        R.id.spinnerCcAeropuertoAisladoresC to "AS47",
        R.id.spinnerCcAeropuertoConectoresA to "AK48",
        R.id.spinnerCcAeropuertoConectoresB to "AO48",
        R.id.spinnerCcAeropuertoConectoresC to "AS48",
        R.id.spinnerCcAeropuertoEngancheA to "AK49",
        R.id.spinnerCcAeropuertoEngancheB to "AO49",
        R.id.spinnerCcAeropuertoEngancheC to "AS49",
        R.id.spinnerCcAeropuertoConductorA to "AK50",
        R.id.spinnerCcAeropuertoConductorB to "AO50",
        R.id.spinnerCcAeropuertoConductorC to "AS50",
        R.id.spinnerCcSantaInesEstadoFisicoA to "BI46",
        R.id.spinnerCcSantaInesEstadoFisicoB to "BM46",
        R.id.spinnerCcSantaInesEstadoFisicoC to "BQ46",
        R.id.spinnerCcSantaInesAisladoresA to "BI47",
        R.id.spinnerCcSantaInesAisladoresB to "BM47",
        R.id.spinnerCcSantaInesAisladoresC to "BQ47",
        R.id.spinnerCcSantaInesConectoresA to "BI48",
        R.id.spinnerCcSantaInesConectoresB to "BM48",
        R.id.spinnerCcSantaInesConectoresC to "BQ48",
        R.id.spinnerCcSantaInesEngancheA to "BI49",
        R.id.spinnerCcSantaInesEngancheB to "BM49",
        R.id.spinnerCcSantaInesEngancheC to "BQ49",
        R.id.spinnerCcSantaInesConductorA to "BI50",
        R.id.spinnerCcSantaInesConductorB to "BM50",
        R.id.spinnerCcSantaInesConductorC to "BQ50",
        R.id.spinnerTiRc229ConectoresA to "H55",
        R.id.spinnerTiRc229ConectoresB to "K55",
        R.id.spinnerTiRc229ConectoresC to "N55",
        R.id.spinnerTiRc229PorcelanaA to "H56",
        R.id.spinnerTiRc229PorcelanaB to "K56",
        R.id.spinnerTiRc229PorcelanaC to "N56",
        R.id.spinnerTiRc229LimpiezaA to "H57",
        R.id.spinnerTiRc229LimpiezaB to "K57",
        R.id.spinnerTiRc229LimpiezaC to "N57",
        R.id.spinnerTiRc229CableadoA to "H58",
        R.id.spinnerTiRc229CableadoB to "K58",
        R.id.spinnerTiRc229CableadoC to "N58",
        R.id.spinnerTiRc229TierraA to "H59",
        R.id.spinnerTiRc229TierraB to "K59",
        R.id.spinnerTiRc229TierraC to "N59",
        R.id.spinnerTuRc229ConectoresA to "X55",
        R.id.spinnerTuRc229ConectoresB to "AA55",
        R.id.spinnerTuRc229ConectoresC to "AD55",
        R.id.spinnerTuRc229PorcelanaA to "X56",
        R.id.spinnerTuRc229PorcelanaB to "AA56",
        R.id.spinnerTuRc229PorcelanaC to "AD56",
        R.id.spinnerTuRc229LimpiezaA to "X57",
        R.id.spinnerTuRc229LimpiezaB to "AA57",
        R.id.spinnerTuRc229LimpiezaC to "AD57",
        R.id.spinnerTuRc229CableadoA to "X58",
        R.id.spinnerTuRc229CableadoB to "AA58",
        R.id.spinnerTuRc229CableadoC to "AD58",
        R.id.spinnerTuRc229TierraA to "X59",
        R.id.spinnerTuRc229TierraB to "AA59",
        R.id.spinnerTuRc229TierraC to "AD59",
        R.id.spinnerFpSalidaEstadoMonte to "AR55",
        R.id.spinnerFpSalidaEstadoAereo to "AV55",
        R.id.spinnerFpSalidaEstadoSanta to "AZ55",
        R.id.spinnerFpSalidaAisladoresMonte to "AR56",
        R.id.spinnerFpSalidaAisladoresAereo to "AV56",
        R.id.spinnerFpSalidaAisladoresSanta to "AZ56",
        R.id.spinnerFpSalidaConectoresMonte to "AR57",
        R.id.spinnerFpSalidaConectoresAereo to "AV57",
        R.id.spinnerFpSalidaConectoresSanta to "AZ57",
        R.id.spinnerFpSalidaConductorMonte to "AR58",
        R.id.spinnerFpSalidaConductorAereo to "AV58",
        R.id.spinnerFpSalidaConductorSanta to "AZ58",
        R.id.spinnerFpSalidaConexionMonte to "AR59",
        R.id.spinnerFpSalidaConexionAereo to "AV59",
        R.id.spinnerFpSalidaConexionSanta to "AZ59",

        )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.montecitos)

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
                        R.id.editObservaciones,
                        R.id.editObservaciones2,
                        R.id.editTextPrimR,
                        R.id.editTextSecR,
                        R.id.editTextPrimS,
                        R.id.editTextSecS,
                        R.id.editTextPrimT,
                        R.id.editTextSecT,
                        R.id.editTextAceite,
                        R.id.editTextAT,
                        R.id.editTextBT,
                        R.id.editTextColorGel,
                        R.id.editTextPosicionConmutador,
                        R.id.editObservaciones3,
                        R.id.editObservaciones4,
                        R.id.editObservaciones5,
                        R.id.editObservaciones6,
                        R.id.editObservaciones7,
                        R.id.editECargo, -> {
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


                        R.id.radioCuba20,
                        R.id.radioCuba25,
                        R.id.radioCuba80,
                        R.id.radioIluminacionOptima,
                        R.id.radioIluminacionRegular,
                        R.id.radioAseoSi,
                        R.id.radioAseoNo,
                        R.id.radioMalezaSi,
                        R.id.radioMalezaNo,
                        R.id.radioTrituradoOptimo,
                        R.id.radioTrituradoRegular,
                        R.id.radioEncerramientoOptimo,
                        R.id.radioEncerramientoRegular,
                        R.id.radioCandadoOptimo,
                        R.id.radioCandadoRegular,
                        R.id.radioAccesoVehicularOptimo,
                        R.id.radioAccesoVehicularRegular,
                        R.id.radioZonaTransitoVehicularOptimo,
                        R.id.radioZonaTransitoVehicularRegular,
                        R.id.radioCanalAguasLluviasOptimo,
                        R.id.radioCanalAguasLluviasRegular,
                        R.id.radioCamaraVigilanciaOptimo,
                        R.id.radioCamaraVigilanciaRegular, -> {
                            val radioButton = findViewById<RadioButton>(viewId)
                            cell.setCellValue(if (radioButton.isChecked) "X" else "")
                        }
                    }

                } catch (e: Exception) {
                    e.printStackTrace()
                }
            }


            // Guardar datos extras (Número de OT, Fecha, Ejecutó) - Fuera del bucle
            val cellOTExtra = CellReference("J52")
            val rowOTExtra = sheet.getRow(cellOTExtra.row) ?: sheet.createRow(cellOTExtra.row)
            rowOTExtra.createCell(cellOTExtra.col.toInt()).setCellValue(editTextOT.text.toString())

            val cellFechaExtra = CellReference("AN52")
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
            val cellEjecutoExtra = CellReference("J75")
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