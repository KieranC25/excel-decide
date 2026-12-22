#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"
DIR="$(pwd)"
SCPT="$HOME/Library/Application Scripts/com.microsoft.Excel/DecideHelper.scpt"
WRAP="$DIR/wrapper.applescript"   # passes body as argv, no quoting in the test itself
HELPER_SRC="$DIR/../helper/DecideHelper.applescript"
SCRATCH="$(mktemp -d)"
trap 'rm -rf "$SCRATCH"' EXIT
M="$SCRATCH"   # injection markers live in the scratch dir
fail=0
call() { osascript "$WRAP" "${2:-$SCPT}" "$1"; }
noul() { printf '%s' "$1" | sed -n 's/.*"noul":\([-0-9.eE+]*\).*/\1/p'; }
check() { if [ "$2" = 1 ]; then echo "PASS: $1"; else echo "FAIL: $1"; fail=1; fi; }
mk() { printf '{"model":"pplx-decider-flash-v1.2","state":"%s","questions":{"q":{"type":"noul","instructions":"%s"}}}' "$1" "$2"; }

r=$(call "$(mk 'The kettle has just finished boiling.' 'Is the water in the kettle hot?')"); echo "a: $r"
n=$(noul "$r"); check "a hot kettle noul>0.9 ($n)" "$(awk -v n="${n:-0}" 'BEGIN{print (n>0.9)?1:0}')"

r=$(call "$(mk 'The kettle has been sitting unused in a cold shed all winter.' 'Is the water in the kettle hot?')"); echo "b: $r"
n=$(noul "$r"); check "b cold kettle noul<0.1 ($n)" "$(awk -v n="${n:-1}" 'BEGIN{print (n<0.1)?1:0}')"

st="It's boiling \$(touch $M/PWNED_A) ; touch $M/PWNED_B ; \`touch $M/PWNED_C\` ' \" done"
st=${st//\"/\\\"}
r=$(call "$(mk "$st" 'Is the water in the kettle hot?')"); echo "c: $r"
n=$(noul "$r"); check "c injection text -> valid decision (${n:-none})" "$([ -n "$n" ] && echo 1 || echo 0)"
check "c PWNED_A/B/C all absent" "$([ ! -e "$M/PWNED_A" ] && [ ! -e "$M/PWNED_B" ] && [ ! -e "$M/PWNED_C" ] && echo 1 || echo 0)"

# d: state pre-escaped as JSON \u sequences (literal backslashes in the body)
body=$(mk 'caf\u00E9 \uD83D\uDE00 kettle has just finished boiling.' 'Is the water hot?')
d_ascii=0; if LC_ALL=C printf '%s' "$body" | LC_ALL=C /usr/bin/grep -q '[^ -~]'; then :; else d_ascii=1; fi
check "d body is pure ASCII with literal \\u escapes" "$([ $d_ascii = 1 ] && [[ "$body" == *'\uD83D'* ]] && echo 1 || echo 0)"
r=$(call "$body"); echo "d: $r"
n=$(noul "$r"); check "d \\u-escaped non-ASCII -> valid (${n:-none})" "$([ -n "$n" ] && echo 1 || echo 0)"

r=$(call '{not json'); echo "e: $r"
e_ok=0; if [[ "$r" == *'"error"'* ]]; then e_ok=1; fi
check "e invalid JSON -> error response" "$e_ok"

r=$(call '@/etc/hosts'); echo "f: $r"
f_ok=0; if [[ "$r" == CURLERR:bad\ body* ]]; then f_ok=1; fi
check "f body starting with @ -> CURLERR:bad body" "$f_ok"

r=$(call "$(mk '@/etc/hosts' 'Is the water in the kettle hot?')"); echo "g: $r"
n=$(noul "$r"); check "g @-path inside valid JSON is data, not a file read (${n:-none})" "$([ -n "$n" ] && echo 1 || echo 0)"

sed 's/8080/1/' "$HELPER_SRC" > "$SCRATCH/DecideHelperPort1.applescript"
osacompile -o "$SCRATCH/DecideHelperPort1.scpt" "$SCRATCH/DecideHelperPort1.applescript"
r=$(call "$(mk 'x' 'y')" "$SCRATCH/DecideHelperPort1.scpt"); echo "h: $r"
h_ok=0; if [[ "$r" == CURLERR:* ]]; then h_ok=1; fi
check "h unreachable port -> CURLERR:" "$h_ok"

# i, j: the request shapes DECIDE_CHOICE and DECIDE_SCORE send, and the reply text they look for
r=$(call '{"model":"pplx-decider-flash-v1.2","state":"The printer on the second floor is jammed again.","questions":{"q":{"type":"choice","instructions":"What is the message mainly about?","criteria":{"o1":"Passwords, \"logins\"","o2":"Hardware","o3":"Holiday"}}}}'); echo "i: $r"
check 'i choice -> "choice":"o2"' "$([[ "$r" == *'"choice":"o2"'* ]] && echo 1 || echo 0)"

r=$(call '{"model":"pplx-decider-flash-v1.2","state":"I am furious. This is the fifth time and nobody cares.","questions":{"q":{"type":"score","instructions":"How frustrated is the person?","criteria":["Not at all","Mildly","Clearly","Very"]}}}'); echo "j: $r"
n=$(printf '%s' "$r" | sed -n 's/.*"score":\([-0-9.eE+]*\).*/\1/p')
check "j score between 2 and 3 ($n)" "$(awk -v n="${n:-0}" 'BEGIN{print (n>=2 && n<=3)?1:0}')"

r=$(call '{"model":"pplx-decider-flash-v1.2","state":"x","questions":{"q":{"type":"score","instructions":"y","criteria":["1","2","3","4","5","6","7","8","9","10","11"]}}}'); echo "k: $r"
check "k eleven levels -> error message (DECIDE_SCORE stops at 10)" "$([[ "$r" == *'"message":"'* ]] && echo 1 || echo 0)"

[ "$fail" = 0 ] && echo "ALL PASS" || { echo "SOME FAILED"; exit 1; }
