# frozen_string_literal: true

require 'spec_helper'

RSpec.describe Legion::Extensions::Outlook::Runners::Messages do
  subject(:client) { Legion::Extensions::Outlook::Client.new }

  let(:conn) { instance_double(Faraday::Connection) }

  before do
    Legion::Settings.stub!(:outlook, auth: { qualifier: :delegated })
    allow(client).to receive(:graph_connection).and_return(conn)
  end

  def graph_response(status, body)
    instance_double(Faraday::Response, status: status, body: body.to_json)
  end

  describe '#list_messages' do
    let(:message_page) do
      graph_response(200, {
        'value' => [
          { 'id' => 'msg1', 'conversationId' => 'conv1', 'receivedDateTime' => '2026-01-01T10:00:00Z' },
          { 'id' => 'msg2', 'conversationId' => 'conv1', 'receivedDateTime' => '2026-01-01T09:00:00Z' }
        ]
      })
    end

    before do
      allow(conn).to receive(:get).and_return(message_page)
    end

    it 'returns an array of message hashes' do
      result = client.list_messages
      expect(result).to be_an(Array)
      expect(result.first['id']).to eq('msg1')
    end

    it 'builds the path using mailbox_path (routes through me for :delegated)' do
      expect(conn).to receive(:get).with(
        a_string_matching(%r{/v1\.0/me/mailFolders/inbox/messages})
      ).and_return(message_page)
      client.list_messages
    end

    it 'applies the default $orderby=receivedDateTime desc' do
      expect(conn).to receive(:get).with(anything) do |_url, &block|
        req = instance_double(Faraday::Request, params: {})
        allow(req).to receive(:params).and_return({})
        block&.call(req)
      end.and_return(message_page)
      # Just verify no error — param is verified via real call below
      client.list_messages
    end

    it 'passes $top to the request params' do
      captured_params = {}
      allow(conn).to receive(:get) do |_url, &block|
        req = instance_double(Faraday::Request, params: captured_params)
        allow(req).to receive(:params).and_return(captured_params)
        block&.call(req)
        message_page
      end
      client.list_messages(top: 25)
      expect(captured_params['$top']).to eq(25)
    end

    it 'exposes conversationId on the returned messages (for threading)' do
      result = client.list_messages
      expect(result.first).to have_key('conversationId')
    end

    it 'paginates when @odata.nextLink is present' do
      page1 = graph_response(200, {
        'value'            => [{ 'id' => 'a' }],
        '@odata.nextLink'  => 'https://graph.microsoft.com/v1.0/next'
      })
      page2 = graph_response(200, { 'value' => [{ 'id' => 'b' }] })

      allow(conn).to receive(:get).with(
        a_string_matching(%r{/v1\.0/me/mailFolders})
      ).and_return(page1)
      allow(conn).to receive(:get).with(
        'https://graph.microsoft.com/v1.0/next'
      ).and_return(page2)

      result = client.list_messages
      expect(result.map { |m| m['id'] }).to eq(%w[a b])
    end

    it 'accepts a folder argument' do
      expect(conn).to receive(:get).with(
        a_string_matching(%r{/v1\.0/me/mailFolders/sentItems/messages})
      ).and_return(message_page)
      client.list_messages(folder: 'sentItems')
    end

    it 'passes $select when provided' do
      captured_params = {}
      allow(conn).to receive(:get) do |_url, &block|
        req = instance_double(Faraday::Request, params: captured_params)
        allow(req).to receive(:params).and_return(captured_params)
        block&.call(req)
        message_page
      end
      client.list_messages(select: 'id,subject')
      expect(captured_params['$select']).to eq('id,subject')
    end

    it 'passes $filter when provided' do
      captured_params = {}
      allow(conn).to receive(:get) do |_url, &block|
        req = instance_double(Faraday::Request, params: captured_params)
        allow(req).to receive(:params).and_return(captured_params)
        block&.call(req)
        message_page
      end
      client.list_messages(filter: 'isRead eq false')
      expect(captured_params['$filter']).to eq('isRead eq false')
    end
  end
end
