#!/bin/bash

sftp -vv -P 9999 user@testing.com.au:/home/user/in <<EOF
put /home/use/QIBT/*.csv
ls
exit
EOF