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

class AyacuchoActivity : AppCompatActivity() {

    // Declaración de variables
    private lateinit var editTextOT: EditText
    private lateinit var editTextFecha: EditText
    private lateinit var editTextHora: EditText
    private lateinit var editTextEjecuto: EditText
    private lateinit var btnGuardar: Button
    private lateinit var editObservaciones: EditText
    private lateinit var radioGroupAlarmas: RadioGroup
    private lateinit var imageViewFirma: ImageView
    private var imageUriFirma: Uri? = null
    private lateinit var btnFirmar: Button
    private val getContentFirma = registerForActivityResult(ActivityResultContracts.GetContent()) { uri: Uri? ->
        uri?.let {
            imageUriFirma = it
            imageViewFirma.setImageURI(it)
        }
    }

    private val excelFileName = "Ayacucho.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101

    // Opciones de los spinners
    private val spinnerOptions = arrayOf("√", "X", "P", "U", "N.A")

    // IDs de todos los spinners para las obciones
    private val spinnerIds = listOf(
        R.id.spinner_porcelana,
        R.id.spinner_conectores,
        R.id.spinner_sf6,
        R.id.spinner_borneras,
        R.id.spinner_cableado,
        R.id.spinner_breaker,
        R.id.spinner_iluminacion,
        R.id.spinner_limpieza,
        R.id.spinner_mandos,
        R.id.spinner_pilotos,
        R.id.spinner_sistema_mecanico,
        R.id.spinner_gab_control,
        R.id.spinner_aisladores,
        R.id.spinner_tierra,
        R.id.spinnerContactosA14,
        R.id.spinnerContactosA13,
        R.id.spinnerConectoresA14,
        R.id.spinnerConectoresA13,
        R.id.spinnerPorcelanaA14,
        R.id.spinnerPorcelanaA13,
        R.id.spinnerMecanismoA14,
        R.id.spinnerMecanismoA13,
        R.id.spinnerAccionamientoA14,
        R.id.spinnerAccionamientoA13,
        R.id.spinnerGabControlA14,
        R.id.spinnerGabControlA13,
        R.id.spinnerAisladoresA14,
        R.id.spinnerAisladoresA13,
        R.id.spinnerPuestaTierraA14,
        R.id.spinnerPuestaTierraA13,
        R.id.spinnerConectoresTiR,
        R.id.spinnerConectoresTiS,
        R.id.spinnerConectoresTiT,
        R.id.spinnerConectoresTuR,
        R.id.spinnerConectoresTuS,
        R.id.spinnerConectoresTuT,
        R.id.spinnerPorcelanaTiR,
        R.id.spinnerPorcelanaTiS,
        R.id.spinnerPorcelanaTiT,
        R.id.spinnerPorcelanaTuR,
        R.id.spinnerPorcelanaTuS,
        R.id.spinnerPorcelanaTuT,
        R.id.spinnerCajaTiR,
        R.id.spinnerCajaTiS,
        R.id.spinnerCajaTiT,
        R.id.spinnerCajaTuR,
        R.id.spinnerCajaTuS,
        R.id.spinnerCajaTuT,
        R.id.spinnerLimpiezaTiR,
        R.id.spinnerLimpiezaTiS,
        R.id.spinnerLimpiezaTiT,
        R.id.spinnerLimpiezaTuR,
        R.id.spinnerLimpiezaTuS,
        R.id.spinnerLimpiezaTuT,
        R.id.spinnerCableadoTiR,
        R.id.spinnerCableadoTiS,
        R.id.spinnerCableadoTiT,
        R.id.spinnerCableadoTuR,
        R.id.spinnerCableadoTuS,
        R.id.spinnerCableadoTuT,
        R.id.spinnerTierraTiR,
        R.id.spinnerTierraTiS,
        R.id.spinnerTierraTiT,
        R.id.spinnerTierraTuR,
        R.id.spinnerTierraTuS,
        R.id.spinnerTierraTuT,
        R.id.spinnerConectoresA11R,
        R.id.spinnerConectoresA11S,
        R.id.spinnerConectoresA11T,
        R.id.spinnerPorcelanaA11R,
        R.id.spinnerPorcelanaA11S,
        R.id.spinnerPorcelanaA11T,
        R.id.spinnerCajaA11R,
        R.id.spinnerCajaA11S,
        R.id.spinnerCajaA11T,
        R.id.sp_conectores,
        R.id.sp_bujes_alta,
        R.id.sp_bujes_baja,
        R.id.sp_termometro_aceite,
        R.id.sp_termometro_devanado,
        R.id.sp_cable_potencia,
        R.id.sp_breaker,
        R.id.sp_bornera,
        R.id.sp_cableado,
        R.id.sp_iluminacion,
        R.id.sp_limpieza,
        R.id.sp_mandos,
        R.id.sp_conectores_34_5,
        R.id.sp_bujes_alta_34_5,
        R.id.sp_bujes_baja_34_5,
        R.id.sp_termometro_aceite_34_5,
        R.id.sp_termometro_devanado_34_5,
        R.id.sp_cable_potencia_34_5,
        R.id.sp_breaker_34_5,
        R.id.sp_bornera_34_5,
        R.id.sp_cableado_34_5,
        R.id.sp_iluminacion_34_5,
        R.id.sp_limpieza_34_5,
        R.id.sp_mandos_34_5,
        R.id.spinnerPorcelanaA41,
        R.id.spinnerPorcelanaA31,
        R.id.spinnerConectoresA41,
        R.id.spinnerConectoresA31,
        R.id.spinnerPresionA41,
        R.id.spinnerPresionA31,
        R.id.spinnerBornerasA41,
        R.id.spinnerBornerasA31,
        R.id.spinnerCableadoA41,
        R.id.spinnerCableadoA31,
        R.id.spinnerBreakerA41,
        R.id.spinnerBreakerA31,
        R.id.spinnerIluminacionA41,
        R.id.spinnerIluminacionA31,
        R.id.spinnerLimpiezaA41,
        R.id.spinnerLimpiezaA31,
        R.id.spinnerMandosA41,
        R.id.spinnerMandosA31,
        R.id.spinnerPilotosA41,
        R.id.spinnerPilotosA31,
        R.id.spinnerSistemaMecA41,
        R.id.spinnerSistemaMecA31,
        R.id.spinnerGabControlA41,
        R.id.spinnerGabControlA31,
        R.id.spinnerAisladoresA41,
        R.id.spinnerAisladoresA31,
        R.id.spinnerPTierraA41,
        R.id.spinnerPTierraA31,
        R.id.spinnerConectoresA15,
        R.id.spinnerPorcelanaA15,
        R.id.spinnerCajaAgrupA15,
        R.id.spinnerMecanismoA15,
        R.id.spinnerAccionamientoA15,
        R.id.spinnerGabControlA15,
        R.id.spinnerAisladoresA15,
        R.id.spinnerPuestaTierraA15,
        R.id.spinnerConectoresR,
        R.id.spinnerConectoresS,
        R.id.spinnerConectoresT,
        R.id.spinnerPorcelanaR,
        R.id.spinnerPorcelanaS,
        R.id.spinnerPorcelanaT,
        R.id.spinnerCajaR,
        R.id.spinnerCajaS,
        R.id.spinnerCajaT,
        R.id.spinnerLimpiezaR,
        R.id.spinnerLimpiezaS,
        R.id.spinnerLimpiezaT,
        R.id.spinnerCableadoR,
        R.id.spinnerCableadoS,
        R.id.spinnerCableadoT,
        R.id.spinnerPTierraR,
        R.id.spinnerPTierraS,
        R.id.spinnerPTierraT,
        R.id.spinnerConectoresB5R,
        R.id.spinnerConectoresB5S,
        R.id.spinnerConectoresB5T,
        R.id.spinnerPorcelanaB5R,
        R.id.spinnerPorcelanaB5S,
        R.id.spinnerPorcelanaB5T,
        R.id.spinnerCajaB5R,
        R.id.spinnerCajaB5S,
        R.id.spinnerCajaB5T,
        R.id.spinnerLimpiezaB5R,
        R.id.spinnerLimpiezaB5S,
        R.id.spinnerLimpiezaB5T,
        R.id.spinnerCableadoB5R,
        R.id.spinnerCableadoB5S,
        R.id.spinnerCableadoB5T,
        R.id.spinnerPTierraB5R,
        R.id.spinnerPTierraB5S,
        R.id.spinnerPTierraB5T,
        R.id.spinnerEstadoTanque,
        R.id.spinnerEstadoGabinete,
        R.id.spinnerBreakers,
        R.id.spinnerDisplay,
        R.id.spinnerAseoGabinete,
        R.id.spinnerOpRemota,
        R.id.spinnerPruebaAC,
        R.id.spinnerPruebaDC,
        R.id.spinnerEstadoTanqueBesote,
        R.id.spinnerEstadoGabineteBesote,
        R.id.spinnerBreakersBesote,
        R.id.spinnerDisplayBesote,
        R.id.spinnerAseoGabineteBesote,
        R.id.spinnerOpRemotaBesote,
        R.id.spinnerPruebaACBesote,
        R.id.spinnerPruebaDCBesote,
        R.id.spinnerEstadoTanqueAyacucho,
        R.id.spinnerEstadoGabineteAyacucho,
        R.id.spinnerBreakersAyacucho,
        R.id.spinnerDisplayAyacucho,
        R.id.spinnerAseoGabineteAyacucho,
        R.id.spinnerOpRemotaAyacucho,
        R.id.spinnerPruebaACAyacucho,
        R.id.spinnerPruebaDCAyacucho,
        R.id.spinnerRele_A21_13_8,
        R.id.spinnerEquipo_A21_13_8,
        R.id.spinnerMandos_A21_13_8,
        R.id.spinnerSenalizacion_A21_13_8,
        R.id.spinnerBorneras_A21_13_8,
        R.id.spinnerCableado_A21_13_8,
        R.id.spinnerPotencia_A21_13_8,
        R.id.spinnerCuchillas_A21_13_8,
        R.id.spinnerConectores_TSA_13_2,
        R.id.spinnerAlta_TSA_13_2,
        R.id.spinnerPotencia_TSA_13_2,
        R.id.spinnerBaja_TSA_13_2,
        R.id.spinnerIluminacion_TSA_13_2,
        R.id.spinnerTierra_TSA_13_2,
        R.id.spinnerLimpieza_TSA_13_2,

        )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "I4",
        R.id.editFecha to "AP5",
        R.id.editHora to "BJ5",
        R.id.editEjecuto to "I5",
        R.id.editTextPresionLeida to "BA13",
        R.id.editTextNumeroManiobras to "BK13",
        R.id.editObservaciones to "AG15",
        R.id.editObservaciones2 to "AE21",
        R.id.editObservaciones3 to "AF27",
        R.id.editObservaciones4 to "BB37",
        R.id.editTextFpA11 to "T38",
        R.id.editTextFaseR to "AG38",
        R.id.editTextFaseS to "AN38",
        R.id.editTextFaseT to "AU38",
        R.id.editObservaciones5 to "AL43",
        R.id.et_temp_aceite to "O52",
        R.id.et_temp_at to "T52",
        R.id.et_temp_bt to "Y52",
        R.id.et_silica_trafo to "AE52",
        R.id.et_silica_comm to "AL52",
        R.id.et_conmutador_pos to "AS52",
        R.id.et_conmutador_man to "AZ52",
        R.id.editObservaciones6 to "A55",
        R.id.editObservaciones7 to "AM62",
        R.id.et_temp_aceite_2 to "O71",
        R.id.et_temp_at_2 to "T71",
        R.id.et_temp_bt_2 to "Y71",
        R.id.et_silica_trafo_2 to "AE71",
        R.id.et_silica_comm_2 to "AL71",
        R.id.et_conmutador_pos_2 to "AS71",
        R.id.et_conmutador_man_2 to "AZ71",
        R.id.editObservaciones8 to "A74",
        R.id.editPresionLeidaA41 to "BJ82",
        R.id.editNumManiobrasA41 to "AY82",
        R.id.editPresionLeidaA31 to "BJ84",
        R.id.editNumManiobrasA31 to "AY84",
        R.id.editObservaciones9 to "AA87",
        R.id.editObservaciones10 to "AN98",
        R.id.editObservaciones11 to "T109",
        R.id.editTextNoManiobras to "M129",
        R.id.editTextNoManiobrasBesote to "AD129",
        R.id.editTextNoManiobrasAyacucho to "AU129",
        R.id.editObservaciones12 to "AZ119",
        R.id.editObservaciones13 to "AO134",
        R.id.editVoltBateria to "J149",
        R.id.editHorasTrabajo to "W149",
        R.id.editObservaciones14 to "A151",
        R.id.editVoltajeCargador to "AI149",
        R.id.editExtractor to "AV149",
        R.id.editObservaciones15 to "Z151",
        R.id.editObservaciones16 to "AY148",
        R.id.editObservaciones17 to "A161",
        R.id.editObservaciones18 to "AK161",
        R.id.editObservaciones19 to "A165",
        R.id.imageViewFirma to "L175",

        //Radio Buttons
        R.id.radioNivel20 to "BI57",
        R.id.radioNivel25 to "BI55",
        R.id.radioNivel80 to "BI53",
        R.id.radioOLTC20 to "BR57",
        R.id.radioOLTC25 to "BR55",
        R.id.radioOLTC80 to "BR53",
        R.id.radioNivel20_2 to "BI76",
        R.id.radioNivel25_2 to "BI74",
        R.id.radioNivel80_2 to "BI72",
        R.id.radioOLTC20_2 to "BR76",
        R.id.radioOLTC25_2 to "BR74",
        R.id.radioOLTC80_2 to "BR72",
        R.id.radioAceiteNormal to "O144",
        R.id.radioAceiteBajo to "W144",
        R.id.radioAguaNormal to "O145",
        R.id.radioAguaBajo to "W145",
        R.id.radioCombustibleNormal to "O146",
        R.id.radioCombustibleBajo to "W146",
        R.id.radioIluminacionOptimo to "O147",
        R.id.radioIluminacionRegular to "W147",
        R.id.radioAseoOptimo to "O148",
        R.id.radioAseoRegular to "W148",
        R.id.radioIluminacionOptimoBanco to "AN144",
        R.id.radioIluminacionRegularBanco to "AV144",
        R.id.radioAseoOptimoBanco to "AN145",
        R.id.radioAseoRegularBanco to "AV145",
        R.id.radioAguaNormalBanco to "AN146",
        R.id.radioAguaBajoBanco to "AV146",
        R.id.radioSulfatoSi to "AN147",
        R.id.radioSulfatoNo to "AV147",
        R.id.radioCargadorSi to "AN148",
        R.id.radioCargadorNo to "AV148",
        R.id.radioIluminacionOptimaPatio to "BK144",
        R.id.radioIluminacionRegularPatio to "BR144",
        R.id.radioLumDefSiPatio to "BK145",
        R.id.radioLumDefNoPatio to "BR145",
        R.id.radioAseoOptimoPatio to "BK146",
        R.id.radioAseoRegularPatio to "BR146",
        R.id.radioIluminacionOptimoModulo to "V156",
        R.id.radioIluminacionRegularModulo to "AG156",
        R.id.radioAseoOptimoModulo to "V157",
        R.id.radioAseoRegularModulo to "AG157",
        R.id.radioAireOptimoModulo to "V158",
        R.id.radioAireRegularModulo to "AG158",
        R.id.radioSensorFuncModulo to "V159",
        R.id.radioSensorFallaModulo to "AG159",
        R.id.radioIluminacionOptimoServiciosAuxiliares to "BF156",
        R.id.radioIluminacionRegularServiciosAuxiliares to "BQ156",
        R.id.radioAseoOptimoServiciosAuxiliares to "BF157",
        R.id.radioAseoRegularServiciosAuxiliares to "BQ157",
        R.id.radioAireOptimoServiciosAuxiliares to "BF158",
        R.id.radioAireRegularServiciosAuxiliares to "BQ158",
        R.id.radioSensorFuncionandoServiciosAuxiliares to "BF159",
        R.id.radioSensorFallaServiciosAuxiliares to "BQ159",



        // Spinners
        R.id.spinner_porcelana to "K12",
        R.id.spinner_conectores to "K13",
        R.id.spinner_sf6 to "K14",
        R.id.spinner_borneras to "K15",
        R.id.spinner_cableado to "K16",
        R.id.spinner_breaker to "K17",
        R.id.spinner_iluminacion to "K18",
        R.id.spinner_limpieza to "AA12",
        R.id.spinner_mandos to "AA13",
        R.id.spinner_pilotos to "AA14",
        R.id.spinner_sistema_mecanico to "AA15",
        R.id.spinner_gab_control to "AA16",
        R.id.spinner_aisladores to "AA17",
        R.id.spinner_tierra to "AA18",
        R.id.spinnerContactosA14 to "J21",
        R.id.spinnerContactosA13 to "M21",
        R.id.spinnerConectoresA14 to "J22",
        R.id.spinnerConectoresA13 to "M22",
        R.id.spinnerPorcelanaA14 to "J23",
        R.id.spinnerPorcelanaA13 to "M23",
        R.id.spinnerMecanismoA14 to "J24",
        R.id.spinnerMecanismoA13 to "M24",
        R.id.spinnerAccionamientoA14 to "Y21",
        R.id.spinnerAccionamientoA13 to "AB21",
        R.id.spinnerGabControlA14 to "Y22",
        R.id.spinnerGabControlA13 to "AB22",
        R.id.spinnerAisladoresA14 to "Y23",
        R.id.spinnerAisladoresA13 to "AB23",
        R.id.spinnerPuestaTierraA14 to "Y24",
        R.id.spinnerPuestaTierraA13 to "AB24",
        R.id.spinnerConectoresTiR to "H28",
        R.id.spinnerConectoresTiS to "L28",
        R.id.spinnerConectoresTiT to "P28",
        R.id.spinnerConectoresTuR to "T28",
        R.id.spinnerConectoresTuS to "X28",
        R.id.spinnerConectoresTuT to "AB28",
        R.id.spinnerPorcelanaTiR to "H29",
        R.id.spinnerPorcelanaTiS to "L29",
        R.id.spinnerPorcelanaTiT to "P29",
        R.id.spinnerPorcelanaTuR to "T29",
        R.id.spinnerPorcelanaTuS to "X29",
        R.id.spinnerPorcelanaTuT to "AB29",
        R.id.spinnerCajaTiR to "H30",
        R.id.spinnerCajaTiS to "L30",
        R.id.spinnerCajaTiT to "P30",
        R.id.spinnerCajaTuR to "T30",
        R.id.spinnerCajaTuS to "X30",
        R.id.spinnerCajaTuT to "AB30",
        R.id.spinnerLimpiezaTiR to "H31",
        R.id.spinnerLimpiezaTiS to "L31",
        R.id.spinnerLimpiezaTiT to "P31",
        R.id.spinnerLimpiezaTuR to "T31",
        R.id.spinnerLimpiezaTuS to "X31",
        R.id.spinnerLimpiezaTuT to "AB31",
        R.id.spinnerCableadoTiR to "H32",
        R.id.spinnerCableadoTiS to "L32",
        R.id.spinnerCableadoTiT to "P32",
        R.id.spinnerCableadoTuR to "T32",
        R.id.spinnerCableadoTuS to "X32",
        R.id.spinnerCableadoTuT to "AB32",
        R.id.spinnerTierraTiR to "H33",
        R.id.spinnerTierraTiS to "L33",
        R.id.spinnerTierraTiT to "P33",
        R.id.spinnerTierraTuR to "T33",
        R.id.spinnerTierraTuS to "X33",
        R.id.spinnerTierraTuT to "AB33",
        R.id.spinnerConectoresA11R to "H38",
        R.id.spinnerConectoresA11S to "L38",
        R.id.spinnerConectoresA11T to "P38",
        R.id.spinnerPorcelanaA11R to "H39",
        R.id.spinnerPorcelanaA11S to "L39",
        R.id.spinnerPorcelanaA11T to "P39",
        R.id.spinnerCajaA11R to "H40",
        R.id.spinnerCajaA11S to "L40",
        R.id.spinnerCajaA11T to "P40",
        R.id.sp_conectores to "M43",
        R.id.sp_bujes_alta to "M44",
        R.id.sp_bujes_baja to "M45",
        R.id.sp_termometro_aceite to "M46",
        R.id.sp_termometro_devanado to "M47",
        R.id.sp_cable_potencia to "M48",
        R.id.sp_breaker to "AE43",
        R.id.sp_bornera to "AE44",
        R.id.sp_cableado to "AE45",
        R.id.sp_iluminacion to "AE46",
        R.id.sp_limpieza to "AE47",
        R.id.sp_mandos to "AE48",
        R.id.sp_conectores_34_5 to "M62",
        R.id.sp_bujes_alta_34_5 to "M63",
        R.id.sp_bujes_baja_34_5 to "M64",
        R.id.sp_termometro_aceite_34_5 to "M65",
        R.id.sp_termometro_devanado_34_5 to "M66",
        R.id.sp_cable_potencia_34_5 to "M67",
        R.id.sp_breaker_34_5 to "AF62",
        R.id.sp_bornera_34_5 to "AF63",
        R.id.sp_cableado_34_5 to "AF64",
        R.id.sp_iluminacion_34_5 to "AF65",
        R.id.sp_limpieza_34_5 to "AF66",
        R.id.sp_mandos_34_5 to "AF67",
        R.id.spinnerPorcelanaA41 to "S82",
        R.id.spinnerPorcelanaA31 to "W82",
        R.id.spinnerConectoresA41 to "S83",
        R.id.spinnerConectoresA31 to "W83",
        R.id.spinnerPresionA41 to "S84",
        R.id.spinnerPresionA31 to "W84",
        R.id.spinnerBornerasA41 to "S85",
        R.id.spinnerBornerasA31 to "W85",
        R.id.spinnerCableadoA41 to "S86",
        R.id.spinnerCableadoA31 to "W86",
        R.id.spinnerBreakerA41 to "S87",
        R.id.spinnerBreakerA31 to "W87",
        R.id.spinnerIluminacionA41 to "S88",
        R.id.spinnerIluminacionA31 to "W88",
        R.id.spinnerLimpiezaA41 to "S89",
        R.id.spinnerLimpiezaA31 to "W89",
        R.id.spinnerMandosA41 to "S90",
        R.id.spinnerMandosA31 to "W90",
        R.id.spinnerPilotosA41 to "S91",
        R.id.spinnerPilotosA31 to "W91",
        R.id.spinnerSistemaMecA41 to "S92",
        R.id.spinnerSistemaMecA31 to "W92",
        R.id.spinnerGabControlA41 to "S93",
        R.id.spinnerGabControlA31 to "W93",
        R.id.spinnerAisladoresA41 to "S94",
        R.id.spinnerAisladoresA31 to "W94",
        R.id.spinnerPTierraA41 to "S95",
        R.id.spinnerPTierraA31 to "W95",
        R.id.spinnerConectoresA15 to "J99",
        R.id.spinnerPorcelanaA15 to "J100",
        R.id.spinnerCajaAgrupA15 to "J101",
        R.id.spinnerMecanismoA15 to "J102",
        R.id.spinnerAccionamientoA15 to "J103",
        R.id.spinnerGabControlA15 to "J104",
        R.id.spinnerAisladoresA15 to "J105",
        R.id.spinnerPuestaTierraA15 to "J106",
        R.id.spinnerConectoresR to "V99",
        R.id.spinnerConectoresS to "AB99",
        R.id.spinnerConectoresT to "AH99",
        R.id.spinnerPorcelanaR to "V100",
        R.id.spinnerPorcelanaS to "AB100",
        R.id.spinnerPorcelanaT to "AH100",
        R.id.spinnerCajaR to "V101",
        R.id.spinnerCajaS to "AB101",
        R.id.spinnerCajaT to "AH101",
        R.id.spinnerLimpiezaR to "V102",
        R.id.spinnerLimpiezaS to "AB102",
        R.id.spinnerLimpiezaT to "AH102",
        R.id.spinnerCableadoR to "V103",
        R.id.spinnerCableadoS to "AB103",
        R.id.spinnerCableadoT to "AH103",
        R.id.spinnerPTierraR to "V104",
        R.id.spinnerPTierraS to "AB104",
        R.id.spinnerPTierraT to "AH104",
        R.id.spinnerConectoresB5R to "H109",
        R.id.spinnerConectoresB5S to "L109",
        R.id.spinnerConectoresB5T to "P109",
        R.id.spinnerPorcelanaB5R to "H110",
        R.id.spinnerPorcelanaB5S to "L110",
        R.id.spinnerPorcelanaB5T to "P110",
        R.id.spinnerCajaB5R to "H111",
        R.id.spinnerCajaB5S to "L111",
        R.id.spinnerCajaB5T to "P111",
        R.id.spinnerLimpiezaB5R to "H112",
        R.id.spinnerLimpiezaB5S to "L112",
        R.id.spinnerLimpiezaB5T to "P112",
        R.id.spinnerCableadoB5R to "H113",
        R.id.spinnerCableadoB5S to "L113",
        R.id.spinnerCableadoB5T to "P113",
        R.id.spinnerPTierraB5R to "H114",
        R.id.spinnerPTierraB5S to "L114",
        R.id.spinnerPTierraB5T to "P114",
        R.id.spinnerEstadoTanque to "M121",
        R.id.spinnerEstadoGabinete to "M122",
        R.id.spinnerBreakers to "M123",
        R.id.spinnerDisplay to "M124",
        R.id.spinnerAseoGabinete to "M125",
        R.id.spinnerOpRemota to "M126",
        R.id.spinnerPruebaAC to "M127",
        R.id.spinnerPruebaDC to "M128",
        R.id.spinnerEstadoTanqueBesote to "AD121",
        R.id.spinnerEstadoGabineteBesote to "AD122",
        R.id.spinnerBreakersBesote to "AD123",
        R.id.spinnerDisplayBesote to "AD124",
        R.id.spinnerAseoGabineteBesote to "AD125",
        R.id.spinnerOpRemotaBesote to "AD126",
        R.id.spinnerPruebaACBesote to "AD127",
        R.id.spinnerPruebaDCBesote to "AD128",
        R.id.spinnerEstadoTanqueAyacucho to "AU121",
        R.id.spinnerEstadoGabineteAyacucho to "AU122",
        R.id.spinnerBreakersAyacucho to "AU123",
        R.id.spinnerDisplayAyacucho to "AU124",
        R.id.spinnerAseoGabineteAyacucho to "AU125",
        R.id.spinnerOpRemotaAyacucho to "AU126",
        R.id.spinnerPruebaACAyacucho to "AU127",
        R.id.spinnerPruebaDCAyacucho to "AU128",
        R.id.spinnerRele_A21_13_8 to "K134",
        R.id.spinnerEquipo_A21_13_8 to "K135",
        R.id.spinnerMandos_A21_13_8 to "K136",
        R.id.spinnerSenalizacion_A21_13_8 to "K137",
        R.id.spinnerBorneras_A21_13_8 to "K138",
        R.id.spinnerCableado_A21_13_8 to "K139",
        R.id.spinnerPotencia_A21_13_8 to "K140",
        R.id.spinnerCuchillas_A21_13_8 to "K141",
        R.id.spinnerConectores_TSA_13_2 to "AD134",
        R.id.spinnerAlta_TSA_13_2 to "AD135",
        R.id.spinnerPotencia_TSA_13_2 to "AD136",
        R.id.spinnerBaja_TSA_13_2 to "AD137",
        R.id.spinnerIluminacion_TSA_13_2 to "AD138",
        R.id.spinnerTierra_TSA_13_2 to "AD139",
        R.id.spinnerLimpieza_TSA_13_2 to "AD140",

        )


    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.ayacucho_contenedor)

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
        radioGroupAlarmas = findViewById(R.id.radioGroupAlarmas)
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

            override fun getDropDownView(position: Int, convertView: View?, parent: ViewGroup): View {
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
                    setPadding(32, 16, 16, 16) // Más padding a la izquierda para mejor visualización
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
        DatePickerDialog(this,
            { _, year, monthOfYear, dayOfMonth ->
                editTextFecha.setText(String.format("%02d/%02d/%04d", dayOfMonth, monthOfYear + 1, year))
            },
            c.get(Calendar.YEAR), c.get(Calendar.MONTH), c.get(Calendar.DAY_OF_MONTH)
        ).show()
    }

    private fun showTimePickerDialog() {
        val c = Calendar.getInstance()
        TimePickerDialog(this,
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
                        R.id.editTextPresionLeida,
                        R.id.editTextNumeroManiobras,
                        R.id.editObservaciones,
                        R.id.editObservaciones2,
                        R.id.editObservaciones3,
                        R.id.editObservaciones4,
                        R.id.editTextFpA11,
                        R.id.editTextFaseR,
                        R.id.editTextFaseS,
                        R.id.editTextFaseT,
                        R.id.editObservaciones5,
                        R.id.et_temp_aceite,
                        R.id.et_temp_at,
                        R.id.et_temp_bt,
                        R.id.et_silica_trafo,
                        R.id.et_silica_comm,
                        R.id.et_conmutador_pos,
                        R.id.et_conmutador_man,
                        R.id.editObservaciones6,
                        R.id.editObservaciones7,
                        R.id.et_temp_aceite_2,
                        R.id.et_temp_at_2,
                        R.id.et_temp_bt_2,
                        R.id.et_silica_trafo_2,
                        R.id.et_silica_comm_2,
                        R.id.et_conmutador_pos_2,
                        R.id.et_conmutador_man_2,
                        R.id.editObservaciones8,
                        R.id.editPresionLeidaA41,
                        R.id.editNumManiobrasA41,
                        R.id.editPresionLeidaA31,
                        R.id.editNumManiobrasA31,
                        R.id.editObservaciones9,
                        R.id.editObservaciones10,
                        R.id.editObservaciones11,
                        R.id.editTextNoManiobras,
                        R.id.editTextNoManiobrasBesote,
                        R.id.editTextNoManiobrasAyacucho,
                        R.id.editObservaciones12,
                        R.id.editObservaciones13,
                        R.id.editVoltBateria,
                        R.id.editHorasTrabajo,
                        R.id.editObservaciones14,
                        R.id.editVoltajeCargador,
                        R.id.editExtractor,
                        R.id.editObservaciones15,
                        R.id.editObservaciones16,
                        R.id.editObservaciones17,
                        R.id.editObservaciones18,
                        R.id.editObservaciones19, -> {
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
                                        anchor.setRow2(cell.rowIndex + 1)
                                        anchor.anchorType = ClientAnchor.AnchorType.MOVE_AND_RESIZE

                                        drawing.createPicture(anchor, pictureIdx)
                                    }
                                } catch (e: Exception) {
                                    e.printStackTrace()
                                }
                            }
                        }


                        R.id.radioNivel20,
                        R.id.radioNivel25,
                        R.id.radioNivel80,
                        R.id.radioOLTC20,
                        R.id.radioOLTC25,
                        R.id.radioOLTC80,
                        R.id.radioNivel20_2,
                        R.id.radioNivel25_2,
                        R.id.radioNivel80_2,
                        R.id.radioOLTC20_2,
                        R.id.radioOLTC25_2,
                        R.id.radioOLTC80_2,
                        R.id.radioAceiteNormal,
                        R.id.radioAceiteBajo,
                        R.id.radioAguaNormal,
                        R.id.radioAguaBajo,
                        R.id.radioCombustibleNormal,
                        R.id.radioCombustibleBajo,
                        R.id.radioIluminacionOptimo,
                        R.id.radioIluminacionRegular,
                        R.id.radioAseoOptimo,
                        R.id.radioAseoRegular,
                        R.id.radioIluminacionOptimoBanco,
                        R.id.radioIluminacionRegularBanco,
                        R.id.radioAseoOptimoBanco,
                        R.id.radioAseoRegularBanco,
                        R.id.radioAguaNormalBanco,
                        R.id.radioAguaBajoBanco,
                        R.id.radioSulfatoSi,
                        R.id.radioSulfatoNo,
                        R.id.radioCargadorSi,
                        R.id.radioCargadorNo,
                        R.id.radioIluminacionOptimaPatio,
                        R.id.radioIluminacionRegularPatio,
                        R.id.radioLumDefSiPatio,
                        R.id.radioLumDefNoPatio,
                        R.id.radioAseoOptimoPatio,
                        R.id.radioAseoRegularPatio,
                        R.id.radioIluminacionOptimoModulo,
                        R.id.radioIluminacionRegularModulo,
                        R.id.radioAseoOptimoModulo,
                        R.id.radioAseoRegularModulo,
                        R.id.radioAireOptimoModulo,
                        R.id.radioAireRegularModulo,
                        R.id.radioSensorFuncModulo,
                        R.id.radioSensorFallaModulo,
                        R.id.radioIluminacionOptimoServiciosAuxiliares,
                        R.id.radioIluminacionRegularServiciosAuxiliares,
                        R.id.radioAseoOptimoServiciosAuxiliares,
                        R.id.radioAseoRegularServiciosAuxiliares,
                        R.id.radioAireOptimoServiciosAuxiliares,
                        R.id.radioAireRegularServiciosAuxiliares,
                        R.id.radioSensorFuncionandoServiciosAuxiliares,
                        R.id.radioSensorFallaServiciosAuxiliares, -> {
                            val radioButton = findViewById<RadioButton>(viewId)
                            cell.setCellValue(if (radioButton.isChecked) "X" else "")
                        }
                    }

                } catch (e: Exception) {
                    e.printStackTrace()
                }
            }


            // Guardar datos extras (Número de OT, Fecha, Ejecutó) - Fuera del bucle
            val cellOTExtra = CellReference("I58")
            val rowOTExtra = sheet.getRow(cellOTExtra.row) ?: sheet.createRow(cellOTExtra.row)
            rowOTExtra.createCell(cellOTExtra.col.toInt()).setCellValue(editTextOT.text.toString())

            val cellFechaExtra = CellReference("AP58")
            val rowFechaExtra = sheet.getRow(cellFechaExtra.row) ?: sheet.createRow(cellFechaExtra.row)
            rowFechaExtra.createCell(cellFechaExtra.col.toInt()).setCellValue(editTextFecha.text.toString())

            val cellEjecutoExtra = CellReference("K92")
            val rowEjecutoExtra = sheet.getRow(cellEjecutoExtra.row) ?: sheet.createRow(cellEjecutoExtra.row)
            rowEjecutoExtra.createCell(cellEjecutoExtra.col.toInt()).setCellValue(editTextEjecuto.text.toString())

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
                put(MediaStore.MediaColumns.MIME_TYPE, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS)
            }

            contentResolver.insert(MediaStore.Files.getContentUri("external"), contentValues)?.let { uri ->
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
            val downloadsDir = Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS)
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