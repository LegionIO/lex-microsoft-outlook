# frozen_string_literal: true

require 'spec_helper'

RSpec.describe Legion::Extensions::Microsoft::Outlook::Runners::Send do
  subject(:client) { Legion::Extensions::Microsoft::Outlook::Client.new }

  let(:conn) { instance_double(Faraday::Connection) }

  before do
    OutlookSpec.settings = { auth: { qualifier: :delegated }, ingest: {} }
    allow(client).to receive(:graph_connection).and_return(conn)
  end

  def response(status, body = '')
    instance_double(Faraday::Response, status: status, body: body)
  end

  # graph_post posts with a block that sets headers/body; return the response.
  def stub_post(response)
    allow(conn).to receive(:post) do |_url, &block|
      req = instance_double(Faraday::Request, headers: {})
      allow(req).to receive(:headers).and_return({})
      allow(req).to receive(:body=)
      block&.call(req)
      response
    end
  end

  let(:args) { { to: ['a@example.com'], subject: 's', body: 'b' } }

  describe '#send_mail success set' do
    [202, 200, 201, 204].each do |status|
      it "reports success on HTTP #{status}" do
        stub_post(response(status))
        expect(client.send_mail(**args)).to eq(result: { success: true })
      end
    end
  end

  describe '#send_mail false-success guard' do
    [400, 401, 403, 429, 500, 503].each do |status|
      it "surfaces HTTP #{status} as an error, never success: true" do
        stub_post(response(status, '{"error":{"message":"nope"}}'))
        expect { client.send_mail(**args) }
          .to raise_error(Legion::Extensions::Microsoft::Outlook::GraphError)
      end
    end
  end

  it 'posts to {mailbox_path}/sendMail' do
    posted = nil
    allow(conn).to receive(:post) do |url, &block|
      posted = url
      req = instance_double(Faraday::Request, headers: {})
      allow(req).to receive(:headers).and_return({})
      allow(req).to receive(:body=)
      block&.call(req)
      response(202)
    end
    client.send_mail(**args)
    expect(posted).to match(%r{/v1\.0/me/sendMail})
  end

  it 'declares send_mail idempotent: false, mcp_tier: :elevated' do
    defn = described_class.definitions[:send_mail]
    expect(defn[:idempotent]).to be(false)
    expect(defn[:mcp_tier]).to eq(:elevated)
  end
end
