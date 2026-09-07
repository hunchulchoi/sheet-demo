FROM nginx:alpine

COPY nginx.conf /etc/nginx/conf.d/default.conf

# 웹 데모 정적 파일 복사
COPY web-demo/index.html /usr/share/nginx/html/index.html
COPY Sheet_Demo_MVP_v1.0.xlsx /usr/share/nginx/html/Sheet_Demo_MVP_v1.0.xlsx
COPY docs /usr/share/nginx/html/docs
COPY templates /usr/share/nginx/html/templates
COPY gas /usr/share/nginx/html/gas

EXPOSE 80

CMD ["nginx", "-g", "daemon off;"]
