# frozen_string_literal: true

require 'spec_helper'

RSpec.describe Legion::Extensions::Microsoft::Outlook::Runners::Folders do
  subject(:client) { Legion::Extensions::Microsoft::Outlook::Client.new }

  let(:conn) { instance_double(Faraday::Connection) }

  before do
    OutlookSpec.settings = { auth: { qualifier: :delegated }, ingest: {} }
    allow(client).to receive(:graph_connection).and_return(conn)
  end

  def graph_response(body)
    instance_double(Faraday::Response, status: 200, body: body.to_json)
  end

  describe '#list_folders' do
    it 'lists mail folders through me/mailFolders' do
      resp = graph_response({ 'value' => [{ 'id' => 'f1' }, { 'id' => 'f2' }] })
      expect(conn).to receive(:get).with(a_string_matching(%r{/v1\.0/me/mailFolders})).and_return(resp)
      expect(client.list_folders[:result].map { |f| f['id'] }).to eq(%w[f1 f2])
    end
  end

  describe '#list_folder_messages' do
    let(:resp) { graph_response({ 'value' => [{ 'id' => 'm1' }] }) }

    %w[inbox sentitems drafts].each do |well_known|
      it "resolves the well-known folder name #{well_known}" do
        expect(conn).to receive(:get)
          .with(a_string_matching(%r{/v1\.0/me/mailFolders/#{well_known}/messages})).and_return(resp)
        client.list_folder_messages(folder: well_known)
      end
    end

    it 'accepts a raw folder id' do
      expect(conn).to receive(:get)
        .with(a_string_matching(%r{/v1\.0/me/mailFolders/AAMk-raw-id/messages})).and_return(resp)
      client.list_folder_messages(folder: 'AAMk-raw-id')
    end
  end
end
