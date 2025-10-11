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

class BelenActivity : AppCompatActivity() {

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

    private val excelFileName = "Belen.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101

    // Opciones de los spinners
    private val spinnerOptions = arrayOf("√", "X", "P", "U", "N.A")

    // IDs de todos los spinners para las obciones
    private val spinnerIds = listOf(
        R.id.spinnerPorcelanaS10,
        R.id.spinnerPorcelanaS20,
        R.id.spinnerPorcelanaS30,
        R.id.spinnerConectoresS10,
        R.id.spinnerConectoresS20,
        R.id.spinnerConectoresS30,
        R.id.spinnerBomerasS10,
        R.id.spinnerBomerasS20,
        R.id.spinnerBomerasS30,
        R.id.spinnerCableadoS10,
        R.id.spinnerCableadoS20,
        R.id.spinnerCableadoS30,
        R.id.spinnerBreakerS10,
        R.id.spinnerBreakerS20,
        R.id.spinnerBreakerS30,
        R.id.spinnerIluminacionS10,
        R.id.spinnerIluminacionS20,
        R.id.spinnerIluminacionS30,
        R.id.spinnerTableroAceiteS10,
        R.id.spinnerTableroAceiteS20,
        R.id.spinnerTableroAceiteS30,
        R.id.spinnerLimpiezaS10,
        R.id.spinnerLimpiezaS20,
        R.id.spinnerLimpiezaS30,
        R.id.spinnerSistemaHidraulicoS10,
        R.id.spinnerSistemaHidraulicoS20,
        R.id.spinnerSistemaHidraulicoS30,
        R.id.spinnerMandosS10,
        R.id.spinnerMandosS20,
        R.id.spinnerMandosS30,
        R.id.spinnerPilotosS10,
        R.id.spinnerPilotosS20,
        R.id.spinnerPilotosS30,
        R.id.spinnerSistemaMecanicoS10,
        R.id.spinnerSistemaMecanicoS20,
        R.id.spinnerSistemaMecanicoS30,
        R.id.spinnerNivelAceiteS10,
        R.id.spinnerNivelAceiteS20,
        R.id.spinnerNivelAceiteS30,
        R.id.spinner_conectores_tis10,
        R.id.spinner_conectores_tis20,
        R.id.spinner_conectores_tis30,
        R.id.spinner_conectores_tus10_tp,
        R.id.spinner_conectores_tus20_tp,
        R.id.spinner_conectores_tus10_dps,
        R.id.spinner_conectores_tus20_dps,
        R.id.spinner_porcelana_tis10,
        R.id.spinner_porcelana_tis20,
        R.id.spinner_porcelana_tis30,
        R.id.spinner_porcelana_tus10_tp,
        R.id.spinner_porcelana_tus20_tp,
        R.id.spinner_porcelana_tus10_dps,
        R.id.spinner_porcelana_tus20_dps,
        R.id.spinner_caja_tis10,
        R.id.spinner_caja_tis20,
        R.id.spinner_caja_tis30,
        R.id.spinner_caja_tus10_tp,
        R.id.spinner_caja_tus20_tp,
        R.id.spinner_caja_tus10_dps,
        R.id.spinner_caja_tus20_dps,
        R.id.spinner_limpieza_tis10,
        R.id.spinner_limpieza_tis20,
        R.id.spinner_limpieza_tis30,
        R.id.spinner_limpieza_tus10_tp,
        R.id.spinner_limpieza_tus20_tp,
        R.id.spinner_limpieza_tus10_dps,
        R.id.spinner_limpieza_tus20_dps,
        R.id.spinner_cableado_tis10,
        R.id.spinner_cableado_tis20,
        R.id.spinner_cableado_tis30,
        R.id.spinner_cableado_tus10_tp,
        R.id.spinner_cableado_tus20_tp,
        R.id.spinner_cableado_tus10_dps,
        R.id.spinner_cableado_tus20_dps,
        R.id.spinner_puesta_tis10,
        R.id.spinner_puesta_tis20,
        R.id.spinner_puesta_tis30,
        R.id.spinner_puesta_tus10_tp,
        R.id.spinner_puesta_tus20_tp,
        R.id.spinner_puesta_tus10_dps,
        R.id.spinner_puesta_tus20_dps,
        R.id.spinner_conectores_sl23,
        R.id.spinner_conectores_sl13,
        R.id.spinner_conectores_sa14,
        R.id.spinner_conectores_sa18,
        R.id.spinner_conectores_sa24,
        R.id.spinner_conectores_sa28,
        R.id.spinner_conectores_sa34,
        R.id.spinner_conectores_sa38,
        R.id.spinner_conectores_st33,
        R.id.spinner_porcelana_sl23,
        R.id.spinner_porcelana_sl13,
        R.id.spinner_porcelana_sa14,
        R.id.spinner_porcelana_sa18,
        R.id.spinner_porcelana_sa24,
        R.id.spinner_porcelana_sa28,
        R.id.spinner_porcelana_sa34,
        R.id.spinner_porcelana_sa38,
        R.id.spinner_porcelana_st33,
        R.id.spinner_mecanismo_sl23,
        R.id.spinner_mecanismo_sl13,
        R.id.spinner_mecanismo_sa14,
        R.id.spinner_mecanismo_sa18,
        R.id.spinner_mecanismo_sa24,
        R.id.spinner_mecanismo_sa28,
        R.id.spinner_mecanismo_sa34,
        R.id.spinner_mecanismo_sa38,
        R.id.spinner_mecanismo_st33,
        R.id.spinner_accionamiento_sl23,
        R.id.spinner_accionamiento_sl13,
        R.id.spinner_accionamiento_sa14,
        R.id.spinner_accionamiento_sa18,
        R.id.spinner_accionamiento_sa24,
        R.id.spinner_accionamiento_sa28,
        R.id.spinner_accionamiento_sa34,
        R.id.spinner_accionamiento_sa38,
        R.id.spinner_accionamiento_st33,
        R.id.spinner_gab_control_sl23,
        R.id.spinner_gab_control_sl13,
        R.id.spinner_gab_control_sa14,
        R.id.spinner_gab_control_sa18,
        R.id.spinner_gab_control_sa24,
        R.id.spinner_gab_control_sa28,
        R.id.spinner_gab_control_sa34,
        R.id.spinner_gab_control_sa38,
        R.id.spinner_gab_control_st33,
        R.id.spinner_aisladores_sl23,
        R.id.spinner_aisladores_sl13,
        R.id.spinner_aisladores_sa14,
        R.id.spinner_aisladores_sa18,
        R.id.spinner_aisladores_sa24,
        R.id.spinner_aisladores_sa28,
        R.id.spinner_aisladores_sa34,
        R.id.spinner_aisladores_sa38,
        R.id.spinner_aisladores_st33,
        R.id.spinner_puesta_tierra_sl23,
        R.id.spinner_puesta_tierra_sl13,
        R.id.spinner_puesta_tierra_sa14,
        R.id.spinner_puesta_tierra_sa18,
        R.id.spinner_puesta_tierra_sa24,
        R.id.spinner_puesta_tierra_sa28,
        R.id.spinner_puesta_tierra_sa34,
        R.id.spinner_puesta_tierra_sa38,
        R.id.spinner_puesta_tierra_st33,
        R.id.spinner_conectores_siemens_r,
        R.id.spinner_conectores_abb_s,
        R.id.spinner_conectores_siemens_t,
        R.id.spinner_bujes_alta_siemens_r,
        R.id.spinner_bujes_alta_abb_s,
        R.id.spinner_bujes_alta_siemens_t,
        R.id.spinner_bujes_baja_siemens_r,
        R.id.spinner_bujes_baja_abb_s,
        R.id.spinner_bujes_baja_siemens_t,
        R.id.spinner_silica_gel_siemens_r,
        R.id.spinner_silica_gel_abb_s,
        R.id.spinner_silica_gel_siemens_t,
        R.id.spinner_term_aceite_siemens_r,
        R.id.spinner_term_aceite_abb_s,
        R.id.spinner_term_aceite_siemens_t,
        R.id.spinner_term_dev_siemens_r,
        R.id.spinner_term_dev_abb_s,
        R.id.spinner_term_dev_siemens_t,
        R.id.spinner_cable_pot_siemens_r,
        R.id.spinner_cable_pot_abb_s,
        R.id.spinner_cable_pot_siemens_t,
        R.id.spinner_breaker_siemens_r,
        R.id.spinner_breaker_abb_s,
        R.id.spinner_breaker_siemens_t,
        R.id.spinner_bornera_siemens_r,
        R.id.spinner_bornera_abb_s,
        R.id.spinner_bornera_siemens_t,
        R.id.spinner_cableado_siemens_r,
        R.id.spinner_cableado_abb_s,
        R.id.spinner_cableado_siemens_t,
        R.id.spinner_iluminacion_siemens_r,
        R.id.spinner_iluminacion_abb_s,
        R.id.spinner_iluminacion_siemens_t,
        R.id.spinner_limpieza_siemens_r,
        R.id.spinner_limpieza_abb_s,
        R.id.spinner_limpieza_siemens_t,
        R.id.spinner_mandos_siemens_r,
        R.id.spinner_mandos_abb_s,
        R.id.spinner_mandos_siemens_t,
        R.id.spinner_dps_siemens_r,
        R.id.spinner_dps_abb_s,
        R.id.spinner_dps_siemens_t,
        R.id.spinner_breaker_alstom,
        R.id.spinner_bornera_alstom,
        R.id.spinner_limpieza_alstom,
        R.id.spinner_bujes_alstom,
        R.id.spinner_dps_alstom,
        R.id.spinner_conectores_alstom,
        R.id.spinner_silica_gel_alstom,
        R.id.spinner_fase_r_prim,
        R.id.spinner_fase_r_secund,
        R.id.spinner_fase_s_prim,
        R.id.spinner_fase_s_secund,
        R.id.spinner_fase_t_prim,
        R.id.spinner_fase_t_secund,

    )

    private val valoresSeleccionados = mutableMapOf<Int, String>()

    // Mapeo de vistas a celdas Excel
    private val cellMapping = mapOf(
        // Campos de texto
        R.id.editNumeroOT to "I4",
        R.id.editFecha to "AP4",
        R.id.editHora to "BJ4",
        R.id.editEjecuto to "I5",
        R.id.editTextNumeroOperacionesS10 to "AM18",
        R.id.editTextNumeroOperacionesS20 to "AQ18",
        R.id.editTextNumeroOperacionesS30 to "AU18",
        R.id.ia_s10_r to "BF13",
        R.id.ia_s20_r to "BF15",
        R.id.ia_s30_r to "BF17",
        R.id.ia_s10_s to "BK13",
        R.id.ia_s20_s to "BK15",
        R.id.ia_s30_s to "BK17",
        R.id.ia_s10_t to "BP13",
        R.id.ia_s20_t to "BP15",
        R.id.ia_s30_t to "BP17",
        R.id.editTextSanMatedFaseR to "AZ23",
        R.id.editTextSanMatedFaseS to "BG23",
        R.id.editTextSanMatedFaseT  to "BN23",
        R.id.editTextTermotasFaseR to "AZ24",
        R.id.editTextTermotasFaseS to "BG24",
        R.id.editTextTermotasFaseT to "BN24",
        R.id.editObservaciones to "AP26",
        R.id.editObservaciones2 to "AU31",
        R.id.editObservaciones3 to "BM41",
        R.id.edit_temp_aceite to "Q52",
        R.id.edit_temp_dev_at to "V52",
        R.id.edit_temp_dev_mt to "AA52",
        R.id.edit_temp_dev_bt to "AF52",
        R.id.edit_silica_gel_trafo to "AK52",
        R.id.edit_silica_gel_conmutador to "AQ52",
        R.id.edit_conmutador_posicion to "AW52",
        R.id.edit_conmutador_no_man to "BC52",
        R.id.editObservaciones4 to "Q55",
        R.id.edit_temperatura_aceite to "Q61",
        R.id.edit_temperatura_devanados to "AA61",
        R.id.edit_silica_gel_trafo_2 to "AK61",
        R.id.edit_silica_gel_conmutador_2 to "AQ61",
        R.id.edit_conmutador_posicion_2 to "AW61",
        R.id.edit_conmutador_no_man_2 to "BC61",
        R.id.editObservaciones5 to "Q64",
        R.id.edit_temp_aceite2 to "Q71",
        R.id.edit_temp_dev_at2 to "V71",
        R.id.edit_temp_dev_mt2 to "AA71",
        R.id.edit_temp_dev_bt2 to "AF71",
        R.id.edit_silica_gel_trafo2 to "AK71",
        R.id.edit_silica_gel_conmutador2 to "AQ71",
        R.id.edit_conmutador_posicion2 to "AW71",
        R.id.edit_conmutador_no_man2 to "BC71",
        R.id.editObservaciones6 to "Q74",
        R.id.imageViewFirma to "H288",

        //Radio Buttons
        R.id.radioCuba20_R to "BJ57",
        R.id.radioCuba25_R to "BJ55",
        R.id.radioCuba80_R to "BJ53",
        R.id.radioOLTC20_R to "BS57",
        R.id.radioOLTC25_R to "BS55",
        R.id.radioOLTC80_R to "BS53",
        R.id.radioCuba20_S to "BJ66",
        R.id.radioCuba25_S to "BJ64",
        R.id.radioCuba80_S to "BJ62",
        R.id.radioOLTC20_S to "BS66",
        R.id.radioOLTC25_S to "BS64",
        R.id.radioOLTC80_S to "BS62",
        R.id.radioCuba20_T to "BJ76",
        R.id.radioCuba25_T to "BJ74",
        R.id.radioCuba80_T to "BJ72",
        R.id.radioOLTC20_T to "BS76",
        R.id.radioOLTC25_T to "BS74",
        R.id.radioOLTC80_T to "BS72",

        // Spinners
        R.id.spinnerPorcelanaS10 to "N12",
        R.id.spinnerPorcelanaS20 to "R12",
        R.id.spinnerPorcelanaS30 to "V12",
        R.id.spinnerConectoresS10 to "N13",
        R.id.spinnerConectoresS20 to "R13",
        R.id.spinnerConectoresS30 to "V13",
        R.id.spinnerBomerasS10 to "N14",
        R.id.spinnerBomerasS20 to "R14",
        R.id.spinnerBomerasS30 to "V14",
        R.id.spinnerCableadoS10 to "N15",
        R.id.spinnerCableadoS20 to "R15",
        R.id.spinnerCableadoS30 to "V15",
        R.id.spinnerBreakerS10 to "N16",
        R.id.spinnerBreakerS20 to "R16",
        R.id.spinnerBreakerS30 to "V16",
        R.id.spinnerIluminacionS10 to "N17",
        R.id.spinnerIluminacionS20 to "R17",
        R.id.spinnerIluminacionS30 to "V17",
        R.id.spinnerTableroAceiteS10 to "N18",
        R.id.spinnerTableroAceiteS20 to "R18",
        R.id.spinnerTableroAceiteS30 to "V18",
        R.id.spinnerLimpiezaS10 to "AM12",
        R.id.spinnerLimpiezaS20 to "AQ12",
        R.id.spinnerLimpiezaS30 to "AU12",
        R.id.spinnerSistemaHidraulicoS10 to "AM13",
        R.id.spinnerSistemaHidraulicoS20 to "AQ13",
        R.id.spinnerSistemaHidraulicoS30 to "AU13",
        R.id.spinnerMandosS10 to "AM14",
        R.id.spinnerMandosS20 to "AQ14",
        R.id.spinnerMandosS30 to "AU14",
        R.id.spinnerPilotosS10 to "AM15",
        R.id.spinnerPilotosS20 to "AQ15",
        R.id.spinnerPilotosS30 to "AU15",
        R.id.spinnerSistemaMecanicoS10 to "AM16",
        R.id.spinnerSistemaMecanicoS20 to "AQ16",
        R.id.spinnerSistemaMecanicoS30 to "AU16",
        R.id.spinnerNivelAceiteS10 to "AM17",
        R.id.spinnerNivelAceiteS20 to "AQ17",
        R.id.spinnerNivelAceiteS30 to "AU17",
        R.id.spinner_conectores_tis10 to "H23",
        R.id.spinner_conectores_tis20 to "L23",
        R.id.spinner_conectores_tis30 to "Q23",
        R.id.spinner_conectores_tus10_tp to "V23",
        R.id.spinner_conectores_tus20_tp to "AA23",
        R.id.spinner_conectores_tus10_dps to "AF23",
        R.id.spinner_conectores_tus20_dps to "AK23",
        R.id.spinner_porcelana_tis10 to "H24",
        R.id.spinner_porcelana_tis20 to "L24",
        R.id.spinner_porcelana_tis30 to "Q24",
        R.id.spinner_porcelana_tus10_tp to "V24",
        R.id.spinner_porcelana_tus20_tp to "AA24",
        R.id.spinner_porcelana_tus10_dps to "AF24",
        R.id.spinner_porcelana_tus20_dps to "AK24",
        R.id.spinner_caja_tis10 to "H25",
        R.id.spinner_caja_tis20 to "L25",
        R.id.spinner_caja_tis30 to "Q25",
        R.id.spinner_caja_tus10_tp to "V25",
        R.id.spinner_caja_tus20_tp to "AA25",
        R.id.spinner_caja_tus10_dps to "AF25",
        R.id.spinner_caja_tus20_dps to "AK25",
        R.id.spinner_limpieza_tis10 to "H26",
        R.id.spinner_limpieza_tis20 to "L26",
        R.id.spinner_limpieza_tis30 to "Q26",
        R.id.spinner_limpieza_tus10_tp to "V26",
        R.id.spinner_limpieza_tus20_tp to "AA26",
        R.id.spinner_limpieza_tus10_dps to "AF26",
        R.id.spinner_limpieza_tus20_dps to "AK26",
        R.id.spinner_cableado_tis10 to "H27",
        R.id.spinner_cableado_tis20 to "L27",
        R.id.spinner_cableado_tis30 to "Q27",
        R.id.spinner_cableado_tus10_tp to "V27",
        R.id.spinner_cableado_tus20_tp to "AA27",
        R.id.spinner_cableado_tus10_dps to "AF27",
        R.id.spinner_cableado_tus20_dps to "AK27",
        R.id.spinner_puesta_tis10 to "H28",
        R.id.spinner_puesta_tis20 to "L28",
        R.id.spinner_puesta_tis30 to "Q28",
        R.id.spinner_puesta_tus10_tp to "V28",
        R.id.spinner_puesta_tus20_tp to "AA28",
        R.id.spinner_puesta_tus10_dps to "AF28",
        R.id.spinner_puesta_tus20_dps to "AK28",
        R.id.spinner_conectores_sl23 to "K32",
        R.id.spinner_conectores_sl13 to "O32",
        R.id.spinner_conectores_sa14 to "S32",
        R.id.spinner_conectores_sa18 to "W32",
        R.id.spinner_conectores_sa24 to "AA32",
        R.id.spinner_conectores_sa28 to "AE32",
        R.id.spinner_conectores_sa34 to "AI32",
        R.id.spinner_conectores_sa38 to "AM32",
        R.id.spinner_conectores_st33 to "AQ32",
        R.id.spinner_porcelana_sl23 to "K33",
        R.id.spinner_porcelana_sl13 to "O33",
        R.id.spinner_porcelana_sa14 to "S33",
        R.id.spinner_porcelana_sa18 to "W33",
        R.id.spinner_porcelana_sa24 to "AA33",
        R.id.spinner_porcelana_sa28 to "AE33",
        R.id.spinner_porcelana_sa34 to "AI33",
        R.id.spinner_porcelana_sa38 to "AM33",
        R.id.spinner_porcelana_st33 to "AQ33",
        R.id.spinner_mecanismo_sl23 to "K34",
        R.id.spinner_mecanismo_sl13 to "O34",
        R.id.spinner_mecanismo_sa14 to "S34",
        R.id.spinner_mecanismo_sa18 to "W34",
        R.id.spinner_mecanismo_sa24 to "AA34",
        R.id.spinner_mecanismo_sa28 to "AE34",
        R.id.spinner_mecanismo_sa34 to "AI34",
        R.id.spinner_mecanismo_sa38 to "AM34",
        R.id.spinner_mecanismo_st33 to "AQ34",
        R.id.spinner_accionamiento_sl23 to "K35",
        R.id.spinner_accionamiento_sl13 to "O35",
        R.id.spinner_accionamiento_sa14 to "S35",
        R.id.spinner_accionamiento_sa18 to "W35",
        R.id.spinner_accionamiento_sa24 to "AA35",
        R.id.spinner_accionamiento_sa28 to "AE35",
        R.id.spinner_accionamiento_sa34 to "AI35",
        R.id.spinner_accionamiento_sa38 to "AM35",
        R.id.spinner_accionamiento_st33 to "AQ35",
        R.id.spinner_gab_control_sl23 to "K36",
        R.id.spinner_gab_control_sl13 to "O36",
        R.id.spinner_gab_control_sa14 to "S36",
        R.id.spinner_gab_control_sa18 to "W36",
        R.id.spinner_gab_control_sa24 to "AA36",
        R.id.spinner_gab_control_sa28 to "AE36",
        R.id.spinner_gab_control_sa34 to "AI36",
        R.id.spinner_gab_control_sa38 to "AM36",
        R.id.spinner_gab_control_st33 to "AQ36",
        R.id.spinner_aisladores_sl23 to "K37",
        R.id.spinner_aisladores_sl13 to "O37",
        R.id.spinner_aisladores_sa14 to "S37",
        R.id.spinner_aisladores_sa18 to "W37",
        R.id.spinner_aisladores_sa24 to "AA37",
        R.id.spinner_aisladores_sa28 to "AE37",
        R.id.spinner_aisladores_sa34 to "AI37",
        R.id.spinner_aisladores_sa38 to "AM37",
        R.id.spinner_aisladores_st33 to "AQ37",
        R.id.spinner_puesta_tierra_sl23 to "K38",
        R.id.spinner_puesta_tierra_sl13 to "O38",
        R.id.spinner_puesta_tierra_sa14 to "S38",
        R.id.spinner_puesta_tierra_sa18 to "W38",
        R.id.spinner_puesta_tierra_sa24 to "AA38",
        R.id.spinner_puesta_tierra_sa28 to "AE38",
        R.id.spinner_puesta_tierra_sa34 to "AI38",
        R.id.spinner_puesta_tierra_sa38 to "AM38",
        R.id.spinner_puesta_tierra_st33 to "AQ38",
        R.id.spinner_conectores_siemens_r to "I42",
        R.id.spinner_conectores_abb_s to "O42",
        R.id.spinner_conectores_siemens_t to "U42",
        R.id.spinner_bujes_alta_siemens_r to "I43",
        R.id.spinner_bujes_alta_abb_s to "O43",
        R.id.spinner_bujes_alta_siemens_t to "U43",
        R.id.spinner_bujes_baja_siemens_r to "I44",
        R.id.spinner_bujes_baja_abb_s to "O44",
        R.id.spinner_bujes_baja_siemens_t to "U44",
        R.id.spinner_silica_gel_siemens_r to "I45",
        R.id.spinner_silica_gel_abb_s to "O45",
        R.id.spinner_silica_gel_siemens_t to "U45",
        R.id.spinner_term_aceite_siemens_r to "I46",
        R.id.spinner_term_aceite_abb_s to "O46",
        R.id.spinner_term_aceite_siemens_t to "U46",
        R.id.spinner_term_dev_siemens_r to "I47",
        R.id.spinner_term_dev_abb_s to "O47",
        R.id.spinner_term_dev_siemens_t to "U47",
        R.id.spinner_cable_pot_siemens_r to "I48",
        R.id.spinner_cable_pot_abb_s to "O48",
        R.id.spinner_cable_pot_siemens_t to "U48",
        R.id.spinner_breaker_siemens_r to "AI42",
        R.id.spinner_breaker_abb_s to "AO42",
        R.id.spinner_breaker_siemens_t to "AU42",
        R.id.spinner_bornera_siemens_r to "AI43",
        R.id.spinner_bornera_abb_s to "AO43",
        R.id.spinner_bornera_siemens_t to "AU43",
        R.id.spinner_cableado_siemens_r to "AI44",
        R.id.spinner_cableado_abb_s to "AO44",
        R.id.spinner_cableado_siemens_t to "AU44",
        R.id.spinner_iluminacion_siemens_r to "AI45",
        R.id.spinner_iluminacion_abb_s to "AO45",
        R.id.spinner_iluminacion_siemens_t to "AU45",
        R.id.spinner_limpieza_siemens_r to "AI46",
        R.id.spinner_limpieza_abb_s to "AO46",
        R.id.spinner_limpieza_siemens_t to "AU46",
        R.id.spinner_mandos_siemens_r to "AI47",
        R.id.spinner_mandos_abb_s to "AO47",
        R.id.spinner_mandos_siemens_t to "AU47",
        R.id.spinner_dps_siemens_r to "AI48",
        R.id.spinner_dps_abb_s to "AO48",
        R.id.spinner_dps_siemens_t to "AU48",
        R.id.spinner_breaker_alstom to "BG42",
        R.id.spinner_bornera_alstom to "BG43",
        R.id.spinner_limpieza_alstom to "BG44",
        R.id.spinner_bujes_alstom to "BG45",
        R.id.spinner_dps_alstom to "BG46",
        R.id.spinner_conectores_alstom to "BG47",
        R.id.spinner_silica_gel_alstom to "BG48",
        R.id.spinner_fase_r_prim to "F56",
        R.id.spinner_fase_r_secund to "J56",
        R.id.spinner_fase_s_prim to "F65",
        R.id.spinner_fase_s_secund to "J65",
        R.id.spinner_fase_t_prim to "F75",
        R.id.spinner_fase_t_secund to "J75",

    )


    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.belen_contenedor)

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
                        R.id.editTextNumeroOperacionesS10,
                        R.id.editTextNumeroOperacionesS20,
                        R.id.editTextNumeroOperacionesS30,
                        R.id.ia_s10_r,
                        R.id.ia_s20_r,
                        R.id.ia_s30_r,
                        R.id.ia_s10_s,
                        R.id.ia_s20_s,
                        R.id.ia_s30_s,
                        R.id.ia_s10_t,
                        R.id.ia_s20_t,
                        R.id.ia_s30_t,
                        R.id.editTextSanMatedFaseR,
                        R.id.editTextSanMatedFaseS,
                        R.id.editTextSanMatedFaseT,
                        R.id.editTextTermotasFaseR,
                        R.id.editTextTermotasFaseS,
                        R.id.editTextTermotasFaseT,
                        R.id.editObservaciones,
                        R.id.editObservaciones2,
                        R.id.editObservaciones3,
                        R.id.edit_temp_aceite,
                        R.id.edit_temp_dev_at,
                        R.id.edit_temp_dev_mt,
                        R.id.edit_temp_dev_bt,
                        R.id.edit_silica_gel_trafo,
                        R.id.edit_silica_gel_conmutador,
                        R.id.edit_conmutador_posicion,
                        R.id.edit_conmutador_no_man,
                        R.id.editObservaciones4,
                        R.id.edit_temperatura_aceite,
                        R.id.edit_temperatura_devanados,
                        R.id.edit_silica_gel_trafo_2,
                        R.id.edit_silica_gel_conmutador_2,
                        R.id.edit_conmutador_posicion_2,
                        R.id.edit_conmutador_no_man_2,
                        R.id.editObservaciones5,
                        R.id.edit_temp_aceite2,
                        R.id.edit_temp_dev_at2,
                        R.id.edit_temp_dev_mt2,
                        R.id.edit_temp_dev_bt2,
                        R.id.edit_silica_gel_trafo2,
                        R.id.edit_silica_gel_conmutador2,
                        R.id.edit_conmutador_posicion2,
                        R.id.edit_conmutador_no_man2,
                        R.id.editObservaciones6, -> {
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


                        R.id.radioCuba20_R,
                        R.id.radioCuba25_R,
                        R.id.radioCuba80_R,
                        R.id.radioOLTC20_R,
                        R.id.radioOLTC25_R,
                        R.id.radioOLTC80_R,
                        R.id.radioCuba20_S,
                        R.id.radioCuba25_S,
                        R.id.radioCuba80_S,
                        R.id.radioOLTC20_S,
                        R.id.radioOLTC25_S,
                        R.id.radioOLTC80_S,
                        R.id.radioCuba20_T,
                        R.id.radioCuba25_T,
                        R.id.radioCuba80_T,
                        R.id.radioOLTC20_T,
                        R.id.radioOLTC25_T,
                        R.id.radioOLTC80_T, -> {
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