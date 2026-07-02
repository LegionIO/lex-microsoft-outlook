# frozen_string_literal: true

require 'spec_helper'

RSpec.describe Legion::Extensions::Microsoft::Outlook::Runners::Messages do
  subject(:client) { Legion::Extensions::Microsoft::Outlook::Client.new }

  let(:conn) { instance_double(Faraday::Connection) }

  before do
    OutlookSpec.settings = { auth: { qualifier: :delegated }, ingest: {} }
    allow(client).to receive(:graph_connection).and_return(conn)
  end

  def graph_response(status, body)
    instance_double(Faraday::Response, status: status, body: body.to_json)
  end

  # Capture request params by yielding a fake request to the block.
  def stub_get_capturing(params_sink, response)
    allow(conn).to receive(:get) do |_url, &block|
      req = instance_double(Faraday::Request, params: params_sink)
      allow(req).to receive(:params).and_return(params_sink)
      block&.call(req)
      response
    end
  end

  describe '#list_messages' do
    let(:page) do
      graph_response(200, { 'value' => [{ 'id' => 'm1', 'conversationId' => 'c1' }] })
    end

    it 'returns { result: [messages] } and routes through me/mailFolders' do
      expect(conn).to receive(:get)
        .with(a_string_matching(%r{/v1\.0/me/mailFolders/inbox/messages})).and_return(page)
      expect(client.list_messages[:result].first['id']).to eq('m1')
    end

    it 'passes $top and default $orderby' do
      captured = {}
      stub_get_capturing(captured, page)
      client.list_messages(top: 25)
      expect(captured['$top']).to eq(25)
      expect(captured['$orderby']).to eq('receivedDateTime desc')
    end

    it 'paginates via @odata.nextLink' do
      p1 = graph_response(200, { 'value' => [{ 'id' => 'a' }], '@odata.nextLink' => 'https://graph.microsoft.com/v1.0/next' })
      p2 = graph_response(200, { 'value' => [{ 'id' => 'b' }] })
      allow(conn).to receive(:get).with(a_string_matching(%r{/mailFolders})).and_return(p1)
      allow(conn).to receive(:get).with('https://graph.microsoft.com/v1.0/next').and_return(p2)
      expect(client.list_messages[:result].map { |m| m['id'] }).to eq(%w[a b])
    end

    it 'rejects a non-whitelisted raw $filter field' do
      expect { client.list_messages(filter: 'body eq nope') }.to raise_error(ArgumentError)
    end

    it 'accepts a whitelisted raw $filter and quotes the value' do
      captured = {}
      stub_get_capturing(captured, page)
      client.list_messages(filter: 'subject eq hello')
      expect(captured['$filter']).to eq("subject eq 'hello'")
    end
  end

  describe '#get_message' do
    it 'fetches a single message by id' do
      resp = graph_response(200, { 'id' => 'msg42' })
      expect(conn).to receive(:get).with(a_string_matching(%r{/v1\.0/me/messages/msg42})).and_return(resp)
      expect(client.get_message(id: 'msg42')[:result]['id']).to eq('msg42')
    end
  end

  describe '#search_messages injection safety' do
    let(:page) { graph_response(200, { 'value' => [] }) }

    it 'quote-encodes a $search breakout payload so it cannot alter structure' do
      captured = {}
      stub_get_capturing(captured, page)
      client.search_messages(query: 'hi" or 1 eq 1')
      # The whole term stays inside one escaped, quoted KQL string.
      expect(captured['$search']).to eq('"hi\\" or 1 eq 1"')
    end

    it 'rejects a non-whitelisted $filter field' do
      expect { client.search_messages(field: 'body', operator: 'eq', value: 'x') }
        .to raise_error(ArgumentError)
    end

    it 'rejects a non-whitelisted / raw operator string' do
      expect { client.search_messages(field: 'subject', operator: "eq 'x' or 1 eq 1", value: 'x') }
        .to raise_error(ArgumentError)
    end

    it 'builds a safe whitelisted filter clause' do
      captured = {}
      stub_get_capturing(captured, page)
      client.search_messages(field: 'subject', operator: 'eq', value: "o'brien")
      expect(captured['$filter']).to eq("subject eq 'o''brien'")
    end
  end
end
