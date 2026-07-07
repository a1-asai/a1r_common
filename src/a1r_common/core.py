import csv
import configparser
import datetime
import glob
import gspread
import openpyxl
import os
import time
from oauth2client.service_account import ServiceAccountCredentials
from a1r_config import Cfg

class common():
    def __init__(self):
        path = self.Cmn_getFullPath('a1r_wk/a1r_config.ini')

        config_ini = configparser.ConfigParser()
        config_ini.read(path, encoding='UTF-8')

        self.C_WKAREA_PATH = config_ini['Common']['WKAREA_PATH']

        # [Menu]
        self.C_MENUFILE_NAME = self.C_WKAREA_PATH + config_ini['Menu']['MENUFILE_NAME']
        self.C_MENU_TBL_TITLE = eval(config_ini['Menu']['MENU_TBL_TITLE'])

        # [Browser]
        self.C_TMPDL_PATH = Cfg.work_tmpdl_path
        #self.C_USRPROFILE_DIR = config_ini['Browser']['USRPROFILE_DIR']
        #self.C_USRPROFILE_DIR2 = config_ini['Browser']['USRPROFILE_DIR2']

        self.C_SC_INFO_MENU = config_ini['ScreenInfomation']['SC_INFO_MENU']
        self.C_SC_INFO_BROWSER = config_ini['ScreenInfomation']['SC_INFO_BROWSER']
        self.C_SC_INFO_SUBMENU = config_ini['ScreenInfomation']['SC_INFO_SUBMENU']
        self.C_SC_INFO_MAIL = config_ini['ScreenInfomation']['SC_INFO_MAIL']

        self.C_COMBO_LIST = eval(config_ini['Browser']['COMBO_LIST'])
        self.C_CTRL_TBL_TITLE = eval(config_ini['Browser']['CTRL_TBL_TITLE'])
        self.C_IMPORTS = eval(config_ini['Browser']['IMPORTS'])
        self.CONST = self

        self.C_Sheet_List = "LIST"
        self.C_L_pos_Status = 2
        self.C_L_pos_No = 3
        self.C_L_pos_CName = 4
        self.C_L_pos_URL = 5
        self.C_L_pos_ID = 6
        self.C_L_pos_PW = 7
        self.C_L_pos_Code = 8
        self.C_L_pos_FileTipe = 9
        self.C_L_pos_notif = 10
        self.C_L_pos_filename = 11
        self.C_L_pos_xp_Pre = 12
        self.C_L_pos_xp_ID = 13
        self.C_L_pos_xp_PW = 14
        self.C_L_pos_xp_SW = 15

        self.C_Sheet_TaioHyo = "対応表"
        self.C_T_Baitai = "媒体"
        self.C_T_Oubobi = "応募日"
        self.C_C_Renrakusaki = '連絡先'
        self.C_C_Baitai = '媒体'
        self.C_C_Seibetsu = '性別'
        self.C_C_Bumon = '部門'
        self.C_C_Kyoten = '拠点'
        self.C_C_Shinchoku = '進捗状況'
        self.C_C_Shimei = '氏名'
        self.C_T_OuboNichiji ='応募日時'

        self.C_Path_tmpDL = Cfg.work_tmpdl_path
        self.C_Path_tmpDLgamen = Cfg.work_tmpdl_gamen_path

        self.C_Split_Char_Plus = "+"
        self.C_Split_Char_Or = "or"

        self.C_HAJIMARI_ROW = 4

        self.C_F_RENZOKU = './../ini/renzoku.ini'
        self.C_F_KICK = Cfg.path_kick_ini
        self.C_F_DATE = './../ini/date.ini'

    def Cmn_getFullPath(self, path1):

        base = os.path.dirname(os.path.abspath(__file__))
        base2 = os.path.join("../", path1)
        basex = ""
        basex = os.path.normpath(os.path.join(base, base2))
        return basex

    def Cmn_getDate(self, zenjitsuFlg):

        kiskf = self.Cmn_getFullPath('ini/date.ini')
        f = open(kiskf, encoding='UTF-8')
        self.Hidzuke = f.read()
        if self.Hidzuke != "":
            dayarray = self.Hidzuke.split("/")
            #date = datetime.datetime.strptime(self.Hidzuke, '%Y/%m/%d')
            #dayarray = format(date, '%Y/%m/%d').split("/")
            rtn = datetime.datetime(int(dayarray[0]), int(dayarray[1]), int(dayarray[2].replace('\n', '')))
        else:
            rtn = datetime.datetime.now()
        if zenjitsuFlg:
            rtn = rtn - datetime.timedelta(1)
        return rtn

    def Cmn_getExcelData(self, p_filepath, p_sheetMei):

        p_filepath = self.Cmn_getFullPath(p_filepath)
        w_wb = openpyxl.load_workbook(p_filepath)

        sheet = w_wb[p_sheetMei]
        list = [[0 for i in range(sheet.max_column)] for j in range(sheet.max_row)]
        for x in range(0, sheet.max_row):
            for y in range(0, sheet.max_column):
                list[x][y] = sheet.cell(row=x + 1, column=y + 1).value

        return list

    def Cmn_writeFile(self, filepath, val):

        # filepath = './../ini/renzoku.ini'
        log_file = open(filepath, 'w', encoding="UTF-8")

        log_file.write(val)
        log_file.close()

    def Cmn_getSpreadData(self, sheetname, targetSS):

        sc = Cmn_SpreadIO()
        w_sp = sc.SpIO_accessSpreadSheet(sheetname, targetSS)
        return w_sp.get_all_values()

    # function
    # get Latest Download File
    def Cmn_rmDownloadedFile(self, w_TmpDlDir):

        if not os.path.isdir(w_TmpDlDir):
            return False

        for name in os.listdir(w_TmpDlDir):
            path = os.path.join(w_TmpDlDir, name)

            # ファイルのみ削除（ディレクトリは無視）
            if os.path.isfile(path):
                try:
                    os.remove(path)
                    print(f"DELETE FILE: {path}")
                except Exception as e:
                    print(f"DELETE FAIL: {path} ({e})")

        return True

    def Cmn_getLatestDownloadedFileName(self, w_TmpDlDir):

        timeout_second = 10
        poll_interval = 0.5
        end_time = time.time() + timeout_second

        while time.time() < end_time:
            files = [
                f for f in glob.glob(os.path.join(w_TmpDlDir, "*"))
                if os.path.isfile(f)
            ]

            if not files:
                time.sleep(poll_interval)
                continue

            # DL途中ファイル除外
            if any(
                    f.endswith((".crdownload", ".tmp"))
                    for f in files
            ):
                time.sleep(poll_interval)
                continue

            # 最新ファイル
            latest = max(files, key=os.path.getmtime)

            # サイズ 0 ガード（rename直後対策）
            if os.path.getsize(latest) == 0:
                time.sleep(poll_interval)
                continue

            return latest  # ← フルパスを返す（正解）

        return None


class Cmn_SpreadIO():

    def __init__(self):
        super().__init__()

        self.common = common()

        # google Spread Linkage Data
        #self.g_json_file = 'a1r_wk/saiyo-kanri-ac59bd246bc1.json'
        self.g_json_file_shiko = Cfg.spread_json_shiko
        self.g_json_file_test = Cfg.spread_json_test
        #self.g_json_file = 'a1r_wk/saiyo-kanri-b52026c1c214.json'

        self.g_file_name = Cfg.spread_ss_test
        self.g_file_name_shiko = Cfg.spread_ss_shiko
        self.sheet_name_UketsukeTchiran = Cfg.sheet_name_uketsuke
        self.sheet_name_MailJoken = Cfg.sheet_name_mail_joken
        self.sheet_name_TaioHyo = Cfg.sheet_name_taiohyo
        self.sheet_name_dra = Cfg.sheet_name_dra
        self.sheet_eigyobi = Cfg.sheet_name_eigyobi
        self.sheet_name_idpw = Cfg.sheet_name_idpw
        #self.sheet_name_timer = 'タイマー'

        #self.g_url = "https://docs.google.com/spreadsheets/d/1uC65Yjdw4p9eZiHj9Cappp6sLSNIdb_s5poO5uCVzIo/edit#gid=997943992"

        self.scope = ['https://spreadsheets.google.com/feeds',
                 'https://www.googleapis.com/auth/drive']

        self.targetSS_shiko = self.SpIO_accessSpread(self.g_file_name_shiko, self.g_json_file_shiko)
        self.targetSS = self.SpIO_accessSpread(self.g_file_name, self.g_json_file_test)
        aa = 1

    def SpIO_getTargetSS_shiko(self):
        return self.targetSS_shiko

    def SpIO_getTargetSS(self):
        return self.targetSS

    def SpIO_accessSpread(self, g_file_name, g_json_file):

        status = True
        g_json_fileFull = self.common.Cmn_getFullPath(g_json_file)

        credentials = ServiceAccountCredentials.from_json_keyfile_name(g_json_fileFull, self.scope)
        gc = gspread.authorize(credentials)
        rtn = None

        try:
            #print("++ access spread ++ " + g_file_name )
            rtn = gc.open(g_file_name)
            #if self.g_json_file2 in g_json_file:
            #rtn = gc.open_by_key("d41f1bf71cf79b7b855396a6d3cc4875da15bd58")
            #else:
            #    rtn = gc.open_by_key("1zfZDBETplvA50ESm9VGEmUHiMkmnLwNn0KmhhRgfIB0")
        except:
            return None
        return rtn

    def SpIO_accessSpreadSheet(self, sheet_name, tSS):
        # sheet_list = [self.targetSS.title for ws in self.targetSS.worksheets()]

        for i in range(1, 10):
            self.wks = tSS.worksheet(sheet_name)
            if self.wks != None:
                break
        return self.wks

class Cmn_QjinSpreadIO():

    def __init__(self):
        super().__init__()

        self.common = common()

        # google Spread Linkage Dat
        self.g_file_name = Cfg.qjin_spreadsheet_name
        self.sheet_name_BaitaiKanri = Cfg.qjin_sheet_baitai_kanri
        self.sheet_name_Msg = Cfg.qjin_sheet_msg
        self.sheet_name_Mst = Cfg.qjin_sheet_mst
        self.g_json_file_test = Cfg.spread_json_test

        self.scope = ['https://spreadsheets.google.com/feeds',
                      'https://www.googleapis.com/auth/drive']

        self.targetSS = self.SpIO_accessSpread(self.g_file_name, self.g_json_file_test)

    def SpIO_getTargetSS(self):

        return self.targetSS

    def SpIO_accessSpread(self, g_file_name, g_json_file):
        g_json_fileFull = self.common.Cmn_getFullPath(g_json_file)
        print("JSON PATH:", g_json_fileFull)
        import os
        print("EXISTS:", os.path.exists(g_json_fileFull))
        credentials = ServiceAccountCredentials.from_json_keyfile_name(g_json_fileFull, self.scope)
        gc = gspread.authorize(credentials)
        rtn = None
        try:
            rtn = gc.open(g_file_name)
        except Exception as e:
            import traceback
            print("SpIO_accessSpread ERROR:", e)
            traceback.print_exc()
            return None
        return rtn

    def qqqqSpIO_accessSpread(self, g_file_name, g_json_file):

        g_json_fileFull = self.common.Cmn_getFullPath(g_json_file)
        credentials = ServiceAccountCredentials.from_json_keyfile_name(g_json_fileFull, self.scope)
        gc = gspread.authorize(credentials)
        time.sleep(5)
        rtn = gc.open(g_file_name)
        return rtn

    def SpIO_accessSpreadSheet(self, sheet_name):
        # sheet_list = [self.targetSS.title for ws in self.targetSS.worksheets()]

        for i in range(1, 10):
            self.wks = self.targetSS.worksheet(sheet_name)
            if self.wks != None:
                break

        return self.wks
        #250911
