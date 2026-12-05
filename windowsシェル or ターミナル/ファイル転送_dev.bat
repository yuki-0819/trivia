@echo off
rem ファイル転送
@echo メインファイルの更新
robocopy /xo /R:0 /np /ns /nc /DCOPY:DAT D:\Users\06019\PycharmProjects\project_auto\top \\172.28.57.132\auto_program\file /xd program config

@echo programフォルダ更新
robocopy /e /xo /R:0 /np /ns /nc /MIR /NDL /NFL /DCOPY:DAT D:\Users\06019\PycharmProjects\project_auto\top\program \\172.28.57.132\auto_program\file\program /xd driver temp __pycache__

@echo ディレクトリ更新
robocopy /e /xo /R:0 /np /ns /nc /MIR /NDL /NFL /DCOPY:DAT D:\Users\06019\PycharmProjects\project_auto\top\program\driver \\172.28.57.132\auto_program\file\program\driver
robocopy /e /xo /R:0 /np /ns /nc /MIR /NDL /NFL /DCOPY:DAT D:\Users\06019\PycharmProjects\project_auto\top\program\temp \\172.28.57.132\auto_program\file\program\temp

@echo コンフィグファイル更新
robocopy /e /xo /R:0 /np /ns /nc /MIR /NDL /NFL /DCOPY:DAT D:\Users\06019\PycharmProjects\project_auto\top\config \\172.28.57.132\auto_program\file\config

@echo 転送が完了しました。
pause