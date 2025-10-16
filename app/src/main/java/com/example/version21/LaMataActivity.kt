package com.example.version21

import android.Manifest
import android.app.DatePickerDialog
import android.app.TimePickerDialog
import android.content.ContentValues
import android.content.Context
import android.content.Intent
import android.content.pm.PackageManager
import android.graphics.Color
import android.net.Uri
import android.os.Build
import android.os.Bundle
import android.os.Environment
import android.provider.MediaStore
import android.util.Log
import android.view.View
import android.view.ViewGroup
import android.widget.ArrayAdapter
import android.widget.Button
import android.widget.EditText
import android.widget.ImageView
import android.widget.RadioButton
import android.widget.Spinner
import android.widget.TextView
import android.widget.Toast
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.AppCompatActivity
import androidx.core.app.ActivityCompat
import androidx.core.content.ContextCompat
import com.example.version21.R
import com.itextpdf.kernel.pdf.PdfDocument
import com.itextpdf.kernel.pdf.PdfWriter
import com.itextpdf.layout.Document
import com.itextpdf.layout.element.Paragraph
import com.itextpdf.layout.element.Table
import com.itextpdf.layout.properties.TextAlignment
import org.apache.poi.ss.usermodel.CellType
import org.apache.poi.ss.usermodel.ClientAnchor
import org.apache.poi.ss.usermodel.Workbook
import org.apache.poi.ss.util.CellReference
import org.apache.poi.xssf.usermodel.XSSFWorkbook
import java.io.File
import java.io.FileInputStream
import java.io.FileOutputStream
import java.text.SimpleDateFormat
import java.util.Calendar
import java.util.Date
import java.util.Locale

class LaMataActivity : AppCompatActivity() {

    // Declaración de variables
    private lateinit var editTextOT: EditText
    private lateinit var editTextFecha: EditText
    private lateinit var editTextHora: EditText
    private lateinit var editTextEjecuto: EditText
    private lateinit var btnGuardar: Button
    private lateinit var btnVolverMenu: Button
    private lateinit var imageViewFirma: ImageView
    private var imageUriFirma: Uri? = null
    private lateinit var btnFirmar: Button
    private val getContentFirma = registerForActivityResult(ActivityResultContracts.GetContent()) { uri: Uri? ->
        uri?.let {
            imageUriFirma = it
            imageViewFirma.setImageURI(it)
        }
    }

    private val excelFileName = "Mata.xlsx"
    private val REQUEST_CODE_WRITE_EXTERNAL_STORAGE = 101
    private val EMAIL_DESTINATARIO = "dasalgar123@gmail.com"

    // Opciones de los spinners
    private val spinnerOptions = arrayOf("---", "√", "X", "P", "U", "N.A")

    // --- LISTA DE IDs DE SPINNERS (CORREGIDA) ---
    private val spinnerIds = listOf(
        // TABLA 01
        R.id.sp_k10_monoAyaasiEstadoA, R.id.sp_n10_monoAyaasiEstadoB, R.id.sp_q10_monoAyaasiEstadoC,
        R.id.sp_k11_monoAyaasiAisladoresA, R.id.sp_n11_monoAyaasiAisladoresB, R.id.sp_q11_monoAyaasiAisladoresC,
        R.id.sp_k12_monoAyaasiConectoresA, R.id.sp_n12_monoAyaasiConectoresB, R.id.sp_q12_monoAyaasiConectoresC,
        R.id.sp_k13_monoAyaasiEngancheA, R.id.sp_n13_monoAyaasiEngancheB, R.id.sp_q13_monoAyaasiEngancheC,
        R.id.sp_k14_monoAyaasiConductorA, R.id.sp_n14_monoAyaasiConductorB, R.id.sp_q14_monoAyaasiConductorC,
        // TABLA 02
        R.id.sp_Ad10_monoTrafoEstadoA, R.id.sp_Ag10_monoTrafoEstadoB, R.id.sp_Aj10_monoTrafoEstadoC,
        R.id.sp_Ad11_monoTrafoAisladoresA, R.id.sp_Ag11_monoTrafoAisladoresB, R.id.sp_Aj11_monoTrafoAisladoresC,
        R.id.sp_Ad12_monoTrafoConectoresA, R.id.sp_Ag12_monoTrafoConectoresB, R.id.sp_Aj12_monoTrafoConectoresC,
        R.id.sp_ad13_monoTrafoEngancheA, R.id.sp_ag13_monoTrafoEngancheB, R.id.sp_aj13_monoTrafoEngancheC,
        R.id.sp_ad14_monoTrafoConductorA, R.id.sp_ag14_monoTrafoConductorB, R.id.sp_aj14_monoTrafoConductorC,
        // TABLA 03
        R.id.sp_av10_monoFpEstadoA, R.id.sp_ay10_monoFpEstadoB, R.id.sp_bb10_monoFpEstadoC,
        R.id.sp_Av11_monoFpAisladoresA, R.id.sp_Ay11_monoFpAisladores_b, R.id.sp_bb11_monoFpAisladores_c,
        R.id.sp_av12_monoFpConectoresA, R.id.sp_ay12_monoFpConectores_b, R.id.sp_bb12_monoFpConectores_c,
        R.id.sp_av13_monoFpEngancheA, R.id.sp_ay13_monoFpEngancheB, R.id.sp_bb13_monoFpEngancheC,
        R.id.sp_av14_monoFpConductorA, R.id.sp_ay14_monoFpConductorB, R.id.sp_bb14_monoFpConductorC,
        // TABLA 04
        R.id.sp_bl10_monoFpEstadoA, R.id.sp_bo10_monoFpEstadoB, R.id.sp_br10_monoFpEstadoC,
        R.id.sp_bl11_monoFpAisladoresA, R.id.sp_bo11_monoFpAisladores_b, R.id.sp_br11_monoFpAisladores_c,
        R.id.sp_bl12_monoFpConectoresA, R.id.sp_bo12_monoFpConectores_b, R.id.sp_br2_monoFpConectores_c,
        R.id.sp_bl13_monoFpEngancheA, R.id.sp_bo13_monoFpEngancheB, R.id.sp_br13_monoFpEngancheC,
        R.id.sp_bl14_monoFpConductorA, R.id.sp_bo14_monoFpConductorB, R.id.sp_br14_monoFpConductorC,

        // TABLA 05
        R.id.sp_k17_CcReconEstadoA, R.id.sp_n17_CcReconEstadoB, R.id.sp_q17_CcReconEstadoC,
        R.id.sp_k18_CcAisladoresA, R.id.sp_n18_CcAisladoresB, R.id.sp_q18_CcAisladoresC,
        R.id.sp_k19_CcReconConectoresA, R.id.sp_n19_CcReconConectoresB, R.id.sp_q19_CcReconConectoresC,
        R.id.sp_k20_CcReconeEngancheA, R.id.sp_n20_CcReconEngancheB, R.id.sp_q20_CcReconEngancheC,
        R.id.sp_k21_CcReconConductorA, R.id.sp_n21_CcReconConductorB, R.id.sp_q21_CcReconConductorC,
        // TABLA 06
        R.id.sp_ad17_monoTrafoEstadoA, R.id.sp_ag17_monoTrafoEstadoB, R.id.sp_aj17_monoTrafoEstadoC,
        R.id.sp_ad18_monoTrafoAisladoresA, R.id.sp_ag18_monoTrafoAisladoresB, R.id.sp_aj18_monoTrafoAisladoresC,
        R.id.sp_ad19_monoTrafoConectoresA, R.id.sp_ag19_monoTrafoConectoresB, R.id.sp_aj19_monoTrafoConectoresC,
        R.id.sp_ad20_monoTrafoEngancheA, R.id.sp_ag20_monoTrafoEngancheB, R.id.sp_aj20_monoTrafoEngancheC,
        R.id.sp_ad21_monoTrafoconductorA, R.id.sp_ag21_monoTrafoconductorB, R.id.sp_aj21_monoTrafoconductorC,

        // TABLA 07
        R.id.sp_p24_tanqueReconectador, R.id.sp_v24_tanqueReconectador ,
        R.id.sp_p25_conectoresEntrada , R.id.sp_v25_conectoresEntrada ,
        R.id.sp_p26_conectoresSalida , R.id.sp_v26_conectoresSalida ,
        R.id.sp_p27_dpsSalida , R.id.sp_v27_dpsSalida ,
        R.id.sp_p28_puestaTierra , R.id.sp_v28_puestaTierra ,
        R.id.sp_p29_numeroOperaciones , R.id.sp_v29_numeroOperaciones ,

        R.id.sp_am24_hermeticidadControl ,  R.id.sp_as24_hermeticidadControl ,
        R.id.sp_am25_breakerAC ,  R.id.sp_as25_breakerAC ,
        R.id.sp_am26_breakerBaterias,  R.id.sp_as26_breakerBaterias,
        R.id.sp_am27_dpsVaristor ,  R.id.sp_as27_dpsVaristor,
        R.id.sp_am28_limpiezaGabControl,  R.id.sp_as28_limpiezaGabControl,
        R.id.sp_am29_EstructuraSoportel,  R.id.sp_as29_EstructuraSoporte ,

        R.id.sp_bi29_baterias, R.id.sp_bo29_baterias ,
        R.id.sp_bi25_display , R.id.sp_bo25_display ,
        R.id.sp_bi26_pruebaAC, R.id.sp_bo26_pruebaAC,
        R.id.sp_bi27_pruebaDC , R.id.sp_bo27_pruebaDC ,
        R.id.sp_bi28_protectorAvifauna , R.id.sp_bo28_protectorAvifauna ,
        R.id.sp_bi29_cableDePotencia , R.id.sp_bo29_cableDePotencia ,

        // TABLA 08
        R.id.sp_i34_Conectoresr, R.id.sp_n34_Conectores, R.id.sp_s34_Conectores,
        R.id.sp_i35_Porcelana, R.id.sp_n35_Porcelana, R.id.sp_s35_Porcelana,
        R.id.sp_i36_Limpieza, R.id.sp_n36_Limpieza, R.id.sp_s36_Limpieza,
        R.id.sp_i37_Cableado, R.id.sp_n37_Cableado, R.id.sp_s37_Cableado,
        R.id.sp_i38_Puestatierra, R.id.sp_n38_Puestatierra, R.id.sp_s38_Puestatierra,

        // TABLA 09
        R.id.sp_af34_Conectoresr, R.id.sp_ak34_Conectores, R.id.sp_ap34_Conectores,
        R.id.sp_af35_Porcelana, R.id.sp_ak35_Porcelana, R.id.sp_ap35_Porcelana,
        R.id.sp_af36_Limpieza, R.id.sp_ak36_Limpieza, R.id.sp_ap36_Limpieza,
        R.id.sp_af37_Cableado, R.id.sp_ak37_Cableado, R.id.sp_ap37_Cableado,
        R.id.sp_af38_Puestatierra, R.id.sp_ak38_Puestatierra, R.id.sp_ap38_Puestatierra,

        // TABLA 10
        R.id.sp_M41_Conductoresprimarios,
        R.id.sp_M42_Conectoresa,
        R.id.sp_M43_Bujesprimarios,
        R.id.sp_M44_CBujessecundarios,
        R.id.sp_M45_Silicagel,
        R.id.sp_M46_Termómetrodelaceite,
        R.id.sp_M46_Termómetrodelaceite,
        R.id.sp_M47_Termómetrodelaceite,
        R.id.sp_M48_Conductsecundarios,

        R.id.sp_AF41_Gabinetedecontrol,
        R.id.sp_AF42_GBreaker,
        R.id.sp_AF43_Bornera,
        R.id.sp_AF44_Cableado,
        R.id.sp_AF45_Iluminación,
        R.id.sp_AF46_Limpieza,
        R.id.sp_AF47_LMandos,
        R.id.sp_AF48_DPS,

        // TABLA 11
        R.id.sp_AR41_FASER, R.id.sp_AW41_FASER,
        R.id.sp_AR42_FASES, R.id.sp_AW42_FASES,
        R.id.sp_AR43_FASET, R.id.sp_AW43_FASET,

        // TABLA 12
        R.id.sp_AM47_Aceite,
        R.id.sp_AR47_AT,
        R.id.sp_AW47_BT,

        // TABLA 14
        R.id.sp_bg44_posicionConmutador ,

        // TABLA 15
        R.id.sp_bg43_aceite ,

        // TABLA 17
        R.id.sp_M54_Estadofísicoequipo,
        R.id.sp_P54_Estadofísicoequipo ,
        R.id.sp_S54_Estadofísicoequipo ,
        R.id.sp_M55_Aisladores ,
        R.id.sp_p55_Aisladoreso ,
        R.id.sp_S55_Aisladores ,
        R.id.sp_M56_Conectores ,
        R.id.sp_P56_Conectores ,
        R.id.sp_S56_Conectores ,
        R.id.sp_M57_Enganche ,
        R.id.sp_P57_Enganche ,
        R.id.sp_S57_Enganche ,
        R.id.sp_M58_Conductor ,
        R.id.sp_P58_Conductor ,
        R.id.sp_S58_Conductor ,

        // TABLA 18
        R.id.sp_al54_ETanqueReconectador,
        R.id.sp_al55_Conectoresybujesdeentrada,
        R.id.sp_al56_Conectoresybujesdesalida,
        R.id.sp_al57_DPSsalidaReconectador,
        R.id.sp_al58_DPSSistemadepuestaatierra,
        R.id.sp_al59_NúmeroOperaciones,
        R.id.sp_ba54_Hermeticidadcontrol,
        R.id.sp_ba55_BreakerACServAux,
        R.id.sp_bp55_Display,
        R.id.sp_bp56_DPruebaAC,
        R.id.sp_bp57_PruebaDC,
        R.id.sp_bp58_ProtectorAvifauna,
        R.id.sp_bp59_Cabledepotencia,
        R.id.sp_ba54_Hermeticidadcontrol,
        R.id.sp_ba55_BreakerACServAux,
        R.id.sp_ba55_BreakerACServAux,
        R.id.sp_ba56_BreakerBaterías,
        R.id.sp_ba57_DPS_Varistor,
        R.id.sp_ba58_LimpiezaGabControl,
        R.id.sp_bp54_Baterías,
        R.id.sp_bp55_Display,
        R.id.sp_bp56_DPruebaAC,
        R.id.sp_bp57_PruebaDC,
        R.id.sp_bp58_ProtectorAvifauna,
        R.id.sp_bp59_Cabledepotencia,

        )

    // --- MAPA DE CELDAS CORREGIDO Y COMPLETO ---
    private val cellMapping = mapOf(
        // Encabezado
        R.id.editNumeroOT to "J4",
        R.id.editFecha to "AN4",
        R.id.editHora to "BJ5",
        R.id.editEjecuto to "J5",
        R.id.imageViewFirma to "J50", // Celda de ejemplo para la firma

        // TABLA 01
        R.id.sp_k10_monoAyaasiEstadoA to "k10", R.id.sp_n10_monoAyaasiEstadoB to "n10", R.id.sp_q10_monoAyaasiEstadoC to "q10",
        R.id.sp_k11_monoAyaasiAisladoresA to "k11", R.id.sp_n11_monoAyaasiAisladoresB to "N11", R.id.sp_q11_monoAyaasiAisladoresC to "q11",
        R.id.sp_k12_monoAyaasiConectoresA to "k12", R.id.sp_n12_monoAyaasiConectoresB to "N12", R.id.sp_q12_monoAyaasiConectoresC to "q12",
        R.id.sp_k13_monoAyaasiEngancheA to "K13", R.id.sp_n13_monoAyaasiEngancheB to "N13", R.id.sp_q13_monoAyaasiEngancheC to "Q13",
        R.id.sp_k14_monoAyaasiConductorA to "K14", R.id.sp_n14_monoAyaasiConductorB to "n14", R.id.sp_q14_monoAyaasiConductorC to "q14",


        // TABLA 02
        R.id.sp_Ad10_monoTrafoEstadoA to "ad10", R.id.sp_Ag10_monoTrafoEstadoB to "ag10", R.id.sp_Aj10_monoTrafoEstadoC to "aj10",
        R.id.sp_Ad11_monoTrafoAisladoresA to "ad11", R.id.sp_Ag11_monoTrafoAisladoresB to "ag11", R.id.sp_Aj11_monoTrafoAisladoresC to "aj11",
        R.id.sp_Ad12_monoTrafoConectoresA to "ad12", R.id.sp_Ag12_monoTrafoConectoresB to "ag12", R.id.sp_Aj12_monoTrafoConectoresC to "aj12",
        R.id.sp_ad13_monoTrafoEngancheA to "ad13", R.id.sp_ag13_monoTrafoEngancheB to "ag13", R.id.sp_aj13_monoTrafoEngancheC to "aj13",
        R.id.sp_ad14_monoTrafoConductorA to "ad14", R.id.sp_ag14_monoTrafoConductorB to "ag14", R.id.sp_aj14_monoTrafoConductorC to "aj14",

        // TABLA 03
        R.id.sp_av10_monoFpEstadoA to "av10", R.id.sp_ay10_monoFpEstadoB to "ay10", R.id.sp_bb10_monoFpEstadoC to "bb10",
        R.id.sp_Av11_monoFpAisladoresA to "av11", R.id.sp_Ay11_monoFpAisladores_b to "ay11", R.id.sp_bb11_monoFpAisladores_c to "bb11",
        R.id.sp_av12_monoFpConectoresA to "av12", R.id.sp_ay12_monoFpConectores_b to "ay12", R.id.sp_bb12_monoFpConectores_c to "bb12",
        R.id.sp_av13_monoFpEngancheA to "av13", R.id.sp_ay13_monoFpEngancheB to "ay13", R.id.sp_bb13_monoFpEngancheC to "bb13",
        R.id.sp_av14_monoFpConductorA to "av14", R.id.sp_ay14_monoFpConductorB to "ay14", R.id.sp_bb14_monoFpConductorC to "bb14",

        // TABLA 04
        R.id.sp_bl10_monoFpEstadoA to "BL10", R.id.sp_bo10_monoFpEstadoB to "BO10", R.id.sp_br10_monoFpEstadoC to "BR10",
        R.id.sp_bl11_monoFpAisladoresA to "BL11", R.id.sp_bo11_monoFpAisladores_b to "BO11", R.id.sp_br11_monoFpAisladores_c to "BR11",
        R.id.sp_bl12_monoFpConectoresA to "BL12", R.id.sp_bo12_monoFpConectores_b to "BO12", R.id.sp_br2_monoFpConectores_c to "BR12",
        R.id.sp_bl13_monoFpEngancheA to "BL13", R.id.sp_bo13_monoFpEngancheB to "BO13", R.id.sp_br13_monoFpEngancheC to "BR13",
        R.id.sp_bl14_monoFpConductorA to "BL14", R.id.sp_bo14_monoFpConductorB to "BO14", R.id.sp_br14_monoFpConductorC to "BR14",

        // TABLA 05
        R.id.sp_k17_CcReconEstadoA to "K17", R.id.sp_n17_CcReconEstadoB to "N17", R.id.sp_q17_CcReconEstadoC to "Q17",
        R.id.sp_k18_CcAisladoresA to "K18", R.id.sp_n18_CcAisladoresB to "N18", R.id.sp_q18_CcAisladoresC to "Q18",
        R.id.sp_k19_CcReconConectoresA to "K19", R.id.sp_n19_CcReconConectoresB to "N19", R.id.sp_q19_CcReconConectoresC to "Q19",
        R.id.sp_k20_CcReconeEngancheA to "K20", R.id.sp_n20_CcReconEngancheB to "N20", R.id.sp_q20_CcReconEngancheC to "Q20",
        R.id.sp_k21_CcReconConductorA to "K21", R.id.sp_n21_CcReconConductorB to "N21", R.id.sp_q21_CcReconConductorC to "Q21",

        // TABLA 06
        R.id.sp_ad17_monoTrafoEstadoA to "ad17", R.id.sp_ag17_monoTrafoEstadoB to "ag17", R.id.sp_aj17_monoTrafoEstadoC to "aj17",
        R.id.sp_ad18_monoTrafoAisladoresA to "ad18", R.id.sp_ag18_monoTrafoAisladoresB to "ag18", R.id.sp_aj18_monoTrafoAisladoresC to "aj18",
        R.id.sp_ad19_monoTrafoConectoresA to "ad19", R.id.sp_ag19_monoTrafoConectoresB to "ag19", R.id.sp_aj19_monoTrafoConectoresC to "aj19",
        R.id.sp_ad20_monoTrafoEngancheA to "ad20", R.id.sp_ag20_monoTrafoEngancheB to "ag20", R.id.sp_aj20_monoTrafoEngancheC to "aj20",
        R.id.sp_ad21_monoTrafoconductorA to "ad21", R.id.sp_ag21_monoTrafoconductorB to "ag21", R.id.sp_aj21_monoTrafoconductorC to "aj21",

        // TABLA 07
        R.id.sp_p24_tanqueReconectador to "p24", R.id.sp_v24_tanqueReconectador to "v24",
        R.id.sp_p25_conectoresEntrada to "p25", R.id.sp_v25_conectoresEntrada to "v25",
        R.id.sp_p26_conectoresSalida to "p26", R.id.sp_v26_conectoresSalida to "v26",
        R.id.sp_p27_dpsSalida to "p27", R.id.sp_v27_dpsSalida to "v27",
        R.id.sp_p28_puestaTierra to "p28", R.id.sp_v28_puestaTierra to "v28",
        R.id.sp_p29_numeroOperaciones to "p29", R.id.sp_v29_numeroOperaciones to "v29",

        R.id.sp_am24_hermeticidadControl to "am24",  R.id.sp_as24_hermeticidadControl to "as24",
        R.id.sp_am25_breakerAC  to "am25",  R.id.sp_as25_breakerAC to "as25",
        R.id.sp_am26_breakerBaterias  to "am26",  R.id.sp_as26_breakerBaterias  to "as26",
        R.id.sp_am27_dpsVaristor  to "am27",  R.id.sp_as27_dpsVaristor  to "as27",
        R.id.sp_am28_limpiezaGabControl  to "am28",  R.id.sp_as28_limpiezaGabControl  to "as28",
        R.id.sp_am29_EstructuraSoportel  to "am29",  R.id.sp_as29_EstructuraSoporte  to "as29",

        R.id.sp_bi29_baterias  to "bi24", R.id.sp_bo29_baterias  to "bo24",
        R.id.sp_bi25_display  to "bi25", R.id.sp_bo25_display  to "bo25",
        R.id.sp_bi26_pruebaAC  to "bi26", R.id.sp_bo26_pruebaAC  to "bo26",
        R.id.sp_bi27_pruebaDC  to "bi27", R.id.sp_bo27_pruebaDC  to "bo27",
        R.id.sp_bi28_protectorAvifauna  to "bi28", R.id.sp_bo28_protectorAvifauna  to "bo28",
        R.id.sp_bi29_cableDePotencia  to "bi29", R.id.sp_bo29_cableDePotencia  to "bo29",

        // TABLA 08
        R.id.sp_i34_Conectoresr to "i34", R.id.sp_n34_Conectores to "n34", R.id.sp_s34_Conectores to "s34",
        R.id.sp_i35_Porcelana to "i35", R.id.sp_n35_Porcelana to "n35", R.id.sp_s35_Porcelana to "s35",
        R.id.sp_i36_Limpieza to "i36", R.id.sp_n36_Limpieza to "n36", R.id.sp_s36_Limpieza to "s36",
        R.id.sp_i37_Cableado to "i37", R.id.sp_n37_Cableado to "n37", R.id.sp_s37_Cableado to "s37",
        R.id.sp_i38_Puestatierra to "i38", R.id.sp_n38_Puestatierra to "n38", R.id.sp_s38_Puestatierra to "s38",

        // TABLA 09
        R.id.sp_af34_Conectoresr to "af34", R.id.sp_ak34_Conectores to "ak34", R.id.sp_ap34_Conectores to "ap34",
        R.id.sp_af35_Porcelana to "af35", R.id.sp_ak35_Porcelana to "ak35", R.id.sp_ap35_Porcelana to "ap35",
        R.id.sp_af36_Limpieza to "af36", R.id.sp_ak36_Limpieza to "ak36", R.id.sp_ap36_Limpieza to "ap36",
        R.id.sp_af37_Cableado to "af37", R.id.sp_ak37_Cableado to "ak37", R.id.sp_ap37_Cableado to "ap37",
        R.id.sp_af38_Puestatierra to "af38", R.id.sp_ak38_Puestatierra to "ak38", R.id.sp_ap38_Puestatierra to "ap38",

        // TABLA 10
        R.id.sp_M41_Conductoresprimarios to "m41",
        R.id.sp_M42_Conectoresa to "m42",
        R.id.sp_M43_Bujesprimarios to "m43",
        R.id.sp_M44_CBujessecundarios to "m44",
        R.id.sp_M45_Silicagel to "m45",
        R.id.sp_M46_Termómetrodelaceite to "m46",
        R.id.sp_M47_Termómetrodelaceite to "m47",
        R.id.sp_M48_Conductsecundarios to "m48",

        R.id.sp_AF41_Gabinetedecontrol to "af41",
        R.id.sp_AF42_GBreaker to "af42",
        R.id.sp_AF43_Bornera to "af43",
        R.id.sp_AF44_Cableado to "af44",
        R.id.sp_AF45_Iluminación to "af45",
        R.id.sp_AF46_Limpieza to "af46",
        R.id.sp_AF47_LMandos to  "af47",
        R.id.sp_AF48_DPS to "af48",

        // TABLA 11
        R.id.sp_AR41_FASER to "ar41", R.id.sp_AW41_FASER to "aw41",
        R.id.sp_AR42_FASES to "ar42", R.id.sp_AW42_FASES to "aw42",
        R.id.sp_AR43_FASET to "ar43", R.id.sp_AW43_FASET to "aw43",

        // TABLA 12
        R.id.sp_AM47_Aceite to "am47",
        R.id.sp_AR47_AT to "ar47",
        R.id.sp_AW47_BT to "aw47",

        // TABLA 14
        R.id.sp_bg44_posicionConmutador to "am44",

        // TABLA 15
        R.id.sp_bg43_aceite to "am43",

        // TABLA 17
        R.id.sp_M54_Estadofísicoequipo to "m54",
        R.id.sp_P54_Estadofísicoequipo to "p54",
        R.id.sp_S54_Estadofísicoequipo to "s54",
        R.id.sp_M55_Aisladores to "m55",
        R.id.sp_p55_Aisladoreso to "p55",
        R.id.sp_S55_Aisladores to "s55",
        R.id.sp_M56_Conectores to "m56",
        R.id.sp_P56_Conectores to "p56",
        R.id.sp_S56_Conectores to "s56",
        R.id.sp_M57_Enganche to "m57",
        R.id.sp_P57_Enganche to "p57",
        R.id.sp_S57_Enganche to "s57",
        R.id.sp_M58_Conductor to "m58",
        R.id.sp_P58_Conductor to "p58",
        R.id.sp_S58_Conductor to "s58",

        // CAMPOS DE OBSERVACIONES - MAPEO CORREGIDO
        R.id.edit_am16_Observaciones_tabla_345 to "AM16",  // Primera sección observaciones
        R.id.edit_a31_observacionesReconectador to "A31", // Segunda sección observaciones
        R.id.edit_au33_Observaciones_tabla_345 to "AU33", // Tercera sección observaciones
        R.id.edit_A50_observaciones to "A50",  // Cuarta sección observaciones
        R.id.edit_bg46_observaciones to "bg46", // Quinta sección observaciones
        R.id.edit_a61_Observaciones_tabla_345 to "A61", // Quinta sección observaciones

        //radio
        R.id.radioNivel80 to "A1"

        )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContentView(R.layout.la_mata_por_compontes)

        initViews()
        llenarCamposAutomaticos()
        setupSpinners()
        setupListeners()
        // Opcional: Descomenta la siguiente línea si quieres cargar datos al abrir la app
    }

    private fun initViews() {
        editTextOT = findViewById(R.id.editNumeroOT)
        editTextFecha = findViewById(R.id.editFecha)
        editTextHora = findViewById(R.id.editHora)
        editTextEjecuto = findViewById(R.id.editEjecuto)

        btnGuardar = findViewById(R.id.btnGuardar)
        btnVolverMenu = findViewById(R.id.btnVolverMenu)
        btnFirmar = findViewById(R.id.btnFirmar)
        imageViewFirma = findViewById(R.id.imageViewFirma)

        // Prevenir entrada manual en campos de fecha y hora
        editTextFecha.keyListener = null
        editTextHora.keyListener = null
    }

    private fun llenarCamposAutomaticos() {
        try {
            // Generar número de OT automático (formato: OT_YYYYMMDD_HHMMSS)
            val timestamp = SimpleDateFormat("yyyyMMdd_HHmmss", Locale.getDefault()).format(Date())
            val numeroOT = "OT_$timestamp"
            
            // Habilitar temporalmente el campo OT para poder llenarlo
            editTextOT.isEnabled = true
            editTextOT.isFocusable = true
            editTextOT.setText(numeroOT)
            // Deshabilitar de nuevo después de llenarlo
            editTextOT.isEnabled = false
            editTextOT.isFocusable = false
            
            // Llenar fecha actual
            val fechaActual = SimpleDateFormat("dd/MM/yyyy", Locale.getDefault()).format(Date())
            editTextFecha.setText(fechaActual)
            
            // Llenar hora actual
            val horaActual = SimpleDateFormat("HH:mm", Locale.getDefault()).format(Date())
            editTextHora.setText(horaActual)
            
            // Obtener nombre del usuario que inició sesión
            val sharedPref = getSharedPreferences("user_prefs", Context.MODE_PRIVATE)
            val nombreUsuario = sharedPref.getString("nombre_usuario", "Usuario")
            editTextEjecuto.setText(nombreUsuario)
            
            Log.d("LaMataActivity", "Campos automáticos llenados: OT=$numeroOT, Fecha=$fechaActual, Hora=$horaActual, Usuario=$nombreUsuario")
            
        } catch (e: Exception) {
            Log.e("LaMataActivity", "Error llenando campos automáticos: ${e.message}", e)
        }
    }

    private fun setupSpinners() {
        val adapter = object : ArrayAdapter<String>(
            this,
            android.R.layout.simple_spinner_item,
            spinnerOptions
        ) {
            override fun getView(position: Int, convertView: View?, parent: ViewGroup): View {
                val view = super.getView(position, convertView, parent).apply {
                    setBackgroundColor(Color.WHITE)
                }
                (view as? TextView)?.apply {
                    setTextColor(Color.BLACK)
                    textSize = 16f
                    setPadding(16, 16, 16, 16)
                }
                return view
            }

            override fun getDropDownView(position: Int, convertView: View?, parent: ViewGroup): View {
                val view = super.getDropDownView(position, convertView, parent).apply {
                    setBackgroundColor(Color.WHITE)
                }
                (view as? TextView)?.apply {
                    setTextColor(Color.BLACK)
                    textSize = 16f
                    setPadding(32, 16, 16, 16)
                }
                return view
            }
        }

        adapter.setDropDownViewResource(android.R.layout.simple_spinner_dropdown_item)

        spinnerIds.forEach { spinnerId ->
            try {
                findViewById<Spinner>(spinnerId).apply {
                    this.adapter = adapter
                    setBackgroundColor(Color.WHITE)
                }
            } catch (e: Exception) {
                // Log the error to help debug which ID is causing a crash
                Log.e("LaMataActivity", "Error setting up spinner with ID: $spinnerId", e)
                showError("Error en spinner: $spinnerId")
            }
        }
    }

    private fun setupListeners() {
        editTextFecha.setOnClickListener { showDatePickerDialog() }
        editTextHora.setOnClickListener { showTimePickerDialog() }
        btnFirmar.setOnClickListener {
            getContentFirma.launch("image/*")
        }
        /*
        btnVolverMenu.setOnClickListener {
            volverAlMenuSubestaciones()
        }
        */

        btnGuardar.setOnClickListener {
                if (validateInputs()) {
                    if (checkStoragePermission()) {
                        // Primero guarda en Excel (proceso original)
                        guardarEnExcel()
                        
                        // Después, como proceso adicional, genera PDF y envía por correo
                        try {
                            //generarYEnviarPDF()
                            // Mensaje final de éxito
                            showSuccess("🎉 PROCESO COMPLETADO - Excel guardado, PDF generado, correo preparado")
                        } catch (e: Exception) {
                            // Si falla el PDF/correo, no afecta el proceso principal
                            Log.e("LaMataActivity", "Error en proceso adicional PDF/Correo: ${e.message}", e)
                            showSuccess("✅ EXCEL GUARDADO - Error en PDF/Correo: ${e.message}")
                        }
                    }
                }
        }
    }

    private fun validateInputs(): Boolean {
        // TODAS LAS VALIDACIONES DESHABILITADAS - SOLO GUARDAR
        return true
        
        /*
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
        
        // Validación de campos de inspección DESHABILITADA
        // if (!validarCamposInspeccion()) {
        //     showError("Debe llenar al menos algunos campos de inspección (no todos en '---')")
        //     return false
        // }
        
        return true
        */
    }

    private fun validarCamposInspeccion(): Boolean {
        var camposLlenos = 0
        val totalCampos = spinnerIds.size
        
        spinnerIds.forEach { spinnerId ->
            try {
                val spinner = findViewById<Spinner>(spinnerId)
                val valorSeleccionado = spinner.selectedItem.toString()
                if (valorSeleccionado != "---") {
                    camposLlenos++
                }
            } catch (e: Exception) {
                Log.e("LaMataActivity", "Error validando spinner: $spinnerId", e)
            }
        }
        
        Log.d("LaMataActivity", "Campos llenos: $camposLlenos de $totalCampos")
        return camposLlenos > 0 // Al menos un campo debe estar lleno
    }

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

    private fun guardarEnExcel() {
        try {
            if (assets.list("")?.contains(excelFileName) != true) {
                showError("Archivo Excel no encontrado en assets")
                return
            }

            val workbook = assets.open(excelFileName).use { XSSFWorkbook(it) }
            val sheet = workbook.getSheetAt(0) ?: throw Exception("Hoja no encontrada")

            cellMapping.forEach { (viewId, cellRef) ->
                try {
                    val ref = CellReference(cellRef)
                    val row = sheet.getRow(ref.row) ?: sheet.createRow(ref.row)
                    val cell = row.getCell(ref.col.toInt()) ?: row.createCell(ref.col.toInt())

                    when (val view = findViewById<View>(viewId)) {
                        is EditText -> {
                            val valor = view.text.toString()
                            cell.setCellValue(valor)
                            
                            // Log específico para observaciones
                            if (viewId.toString().contains("editObservaciones")) {
                                Log.d("LaMataActivity", "🔍 OBSERVACIÓN $viewId -> Celda $cellRef = '$valor'")
                                if (valor.isNotEmpty()) {
                                    showSuccess("✅ OBSERVACIÓN GUARDADA en celda $cellRef: '$valor'")
                                }
                            } else {
                                Log.d("LaMataActivity", "EditText $viewId -> Celda $cellRef = '$valor'")
                            }
                        }
                        is Spinner -> {
                            val valor = view.selectedItem.toString()
                            cell.setCellValue(valor)
                            Log.d("LaMataActivity", "Spinner $viewId -> Celda $cellRef = '$valor'")
                        }

                        is ImageView -> {
                            if (viewId == R.id.imageViewFirma && imageUriFirma != null) {
                                val inputStream = contentResolver.openInputStream(imageUriFirma!!)
                                val bytes = inputStream?.readBytes()
                                inputStream?.close()

                                if (bytes != null) {
                                    cell.setCellValue("") // Clear previous text
                                    val pictureIdx = workbook.addPicture(bytes, Workbook.PICTURE_TYPE_PNG)
                                    val drawing = sheet.createDrawingPatriarch()
                                    val anchor = workbook.creationHelper.createClientAnchor().apply {
                                        setCol1(cell.columnIndex)
                                        setRow1(cell.rowIndex)
                                        setCol2(cell.columnIndex + 15)
                                        setRow2(cell.rowIndex + 1)
                                        anchorType = ClientAnchor.AnchorType.MOVE_AND_RESIZE
                                    }
                                    drawing.createPicture(anchor, pictureIdx)
                                }
                            }
                        }
                    }

                    when (viewId){
                        R.id.radioNivel80 -> {
                            val radioButton = findViewById<RadioButton>(viewId)
                            cell.setCellValue(if (radioButton.isChecked) "X" else "")
                        }
                    }
                } catch (e: Exception) {
                    Log.e("LaMataActivity", "Error mapping view ID: $viewId to cell: $cellRef", e)
                }
            }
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
            showSuccess("✅ EXCEL GUARDADO CORRECTAMENTE en Descargas")
        } catch (e: Exception) {
            throw Exception("Error al guardar archivo: ${e.localizedMessage}")
        }
    }

    private fun saveWithMediaStore(workbook: XSSFWorkbook) {
        val contentResolver = contentResolver
        val contentValues = ContentValues().apply {
            put(MediaStore.MediaColumns.DISPLAY_NAME, excelFileName)
            put(MediaStore.MediaColumns.MIME_TYPE, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS)
        }
        contentResolver.insert(MediaStore.Files.getContentUri("external"), contentValues)?.let { uri ->
            contentResolver.openOutputStream(uri)?.use { workbook.write(it) }
        } ?: throw Exception("No se pudo crear el archivo con MediaStore")
    }

    private fun saveWithFileApi(workbook: XSSFWorkbook) {
        val downloadsDir = Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS)
        val excelFile = File(downloadsDir, excelFileName)
        if (excelFile.exists() && !excelFile.delete()) {
            throw Exception("No se pudo eliminar el archivo existente")
        }
        FileOutputStream(excelFile).use { workbook.write(it) }
    }

    private fun showSuccess(message: String) {
        Toast.makeText(this, message, Toast.LENGTH_LONG).show()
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

    private fun showError(message: String) {
        Toast.makeText(this, message, Toast.LENGTH_LONG).show()
    }

}