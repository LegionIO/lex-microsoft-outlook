FROM legionio/legion

COPY . /usr/src/app/lex-microsoft-outlook

WORKDIR /usr/src/app/lex-microsoft-outlook
RUN bundle install
