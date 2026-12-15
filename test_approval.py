"""오프라인 전용. 임시 폴더의 가상 값만 사용한다."""
import base64,json,tempfile,unittest,win32crypt
from pathlib import Path
from unittest.mock import patch
import approval_file as cfg
import receipt

class Approval(unittest.TestCase):
    def test_convert(self):
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/"dummy.txt"
            fake="  임시#% !'\\$ = @  "
            path.write_bytes((fake+"\r\n").encode("utf-8-sig"))
            self.assertFalse(cfg.registered(path))
            cfg.convert(path)
            self.assertTrue(cfg.registered(path))
            data=path.read_bytes()
            self.assertNotIn(fake.encode(),data)
            blob=base64.b64decode(data[len(cfg.HEADER):],validate=True)
            self.assertEqual(win32crypt.CryptUnprotectData(blob,cfg.ENTROPY,None,None,1)[1],fake.encode())
            with self.assertRaises(ValueError):cfg.convert(path)
            self.assertEqual(data,path.read_bytes())
    def test_invalid(self):
        for value in (b"",b" \n",b"a\nb",b"x\0",b"x"*257,b"\xff"):
            with self.assertRaises(ValueError):cfg.read_line(value)
    def test_no_trial(self):
        with patch.object(cfg,"launch") as launch:
            with self.assertRaises(ValueError):receipt.arm(None,None,None,trial=True,automatic=True)
            with self.assertRaises(ValueError):receipt.arm(None,None,None,trial=True,automatic=True,scheme="http")
            launch.assert_not_called()
    def test_mock_arm(self):
        def prepare(packet):
            packet["autoKey"]="a"*32
            return "mock"
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/"ticket"
            raw=base64.b64encode(b'{"mode":"live","document":{"id":"123"}}').decode()
            with patch.object(receipt,"TICKET",path),patch.object(receipt,"ROOT",Path(folder)),patch.object(receipt,"issue",return_value=raw),patch.object(cfg,"launch",side_effect=prepare) as mock:
                receipt.arm(None,None,None)
                mock.assert_not_called()
                self.assertEqual(json.loads(base64.b64decode(path.read_bytes())),json.loads(base64.b64decode(raw)))
                self.assertEqual(receipt.arm(None,None,None,automatic=True),"mock")
                self.assertEqual(json.loads(base64.b64decode(path.read_bytes()))["document"],{"id":"123","autoKey":"a"*32,"autoScheme":"https"})
                receipt.arm(None,None,None,automatic=True,scheme="http")
                self.assertEqual(json.loads(base64.b64decode(path.read_bytes()))["document"]["autoScheme"],"http")
                with self.assertRaises(ValueError):receipt.arm(None,None,None,automatic=True,scheme="ftp")
    def test_worker_scheme(self):
        from unittest.mock import MagicMock
        for scheme in ("http","https"):
            worker=MagicMock()
            worker.stdout.readline.return_value=b"READY\n"
            worker.poll.return_value=None
            with patch.object(cfg,"_worker",None),patch.object(cfg,"registered",return_value=True),patch.object(cfg.subprocess,"Popen",return_value=worker) as start:
                packet={"id":"0001","until":123,"autoScheme":scheme}
                self.assertIs(cfg.launch(packet),worker)
                self.assertEqual(start.call_args.args[0][-3:],["0001","123",scheme])
                self.assertEqual(len(packet["autoKey"]),32)
    def test_resume_from_saved_record(self):
        from ledger import digest
        with tempfile.TemporaryDirectory() as folder:
            root=Path(folder)
            book=root/"27년 업무 대장.xlsx"
            book.write_bytes(b"synthetic workbook")
            results=root/"결과"
            results.mkdir()
            row={"ID":"001","구분":"원안품의","코드":"BS900","시트":"본부이관","행":26,"상태":"기록 예정","셀":{"O26":"12345"}}
            audit=results/"처리기록_1.json"
            audit.write_text(json.dumps({"저장파일":book.name,"결과해시":digest(book.read_bytes()),"백업":"backup.xlsx","문서":[row]},ensure_ascii=False),encoding="utf8")
            token=root/"resume"
            with patch.object(receipt,"ROOT",root),patch.object(receipt,"RESUME",token):
                self.assertEqual(receipt.resume_rows(book,digest(book.read_bytes())),(audit,[row]))
                receipt.arm_resume(book,row)
                envelope=json.loads(base64.b64decode(token.read_bytes()))
                self.assertEqual((envelope["mode"],envelope["document"]["id"]),("resume","001"))
                book.write_bytes(b"changed workbook")
                with self.assertRaises(ValueError):receipt.arm_resume(book,row)
    def test_compile(self):
        for name in ("실적검토.pyw","결재암호등록.pyw"):
            compile((cfg.ROOT/name).read_bytes(),name,"exec")

if __name__=="__main__":unittest.main()
