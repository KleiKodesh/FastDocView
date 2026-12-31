. /home/user/work/env.sh; c=C$2; cd $1/paged-view/playwright; python3 - <<P
s=open('keptPagesCheck.mjs').read(); k="  await check('a held Enter'"; open('_twice.mjs','w').write(s.replace(k, open('/home/user/work/twice.js').read()+k))
P
cd ..; FASTDOCVIEW_DEV_URL=http://127.0.0.1:5698 PAGED_VIEW_DEMO_PORT=5798 PAGED_VIEW_BROWSER=${!c} timeout 200 node playwright/_twice.mjs --only nothing | grep -v "^PASS"; rm playwright/_twice.mjs
