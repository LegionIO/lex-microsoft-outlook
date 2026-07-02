# frozen_string_literal: true

require 'spec_helper'

# Issue #7 — regression across EVERY read and send runner: each rejects
# me/blank/nil under :application purely via the shared mailbox_path choke
# point, with no per-runner guard.
RSpec.describe 'Legion::Extensions::Microsoft::Outlook :application qualifier' do
  subject(:client) { Legion::Extensions::Microsoft::Outlook::Client.new }

  before do
    OutlookSpec.settings = { auth: { qualifier: :application }, ingest: {} }
    # Never hit the network — mailbox_path must raise before any connection.
    allow(client).to receive(:graph_connection).and_raise('connection should never be built')
  end

  # Each entry: a lambda invoking the runner with a given mailbox value.
  def invoke(runner, mailbox)
    case runner
    when :list_messages        then client.list_messages(mailbox: mailbox)
    when :get_message          then client.get_message(id: 'x', mailbox: mailbox)
    when :search_messages      then client.search_messages(query: 'x', mailbox: mailbox)
    when :list_folders         then client.list_folders(mailbox: mailbox)
    when :list_folder_messages then client.list_folder_messages(folder: 'inbox', mailbox: mailbox)
    when :send_mail            then client.send_mail(to: ['a@b.com'], subject: 's', body: 'b', mailbox: mailbox)
    end
  end

  runners = %i[list_messages get_message search_messages list_folders list_folder_messages send_mail]
  bad_mailboxes = [nil, '', 'me'].freeze

  runners.each do |runner|
    bad_mailboxes.each do |bad|
      it "#{runner} rejects mailbox=#{bad.inspect} under :application via the shared choke point" do
        expect { invoke(runner, bad) }.to raise_error(ArgumentError)
      end
    end
  end

  it 'switching to :application selects the app-only token' do
    expect(Legion::Extensions::Identity::Entra::Helpers::TokenManager)
      .to receive(:load_token).with(:application).and_return('app_token')
    expect(client.entra_token).to eq('app_token')
  end

  it 'the guard lives only in mailbox_path (no per-runner mailbox guards)' do
    dir = File.expand_path('../../../../../../lib/legion/extensions/microsoft/outlook/runners', __dir__)
    Dir[File.join(dir, '*.rb')].each do |path|
      source = File.read(path)
      expect(source).not_to match(/raise.*ArgumentError/),
                            "#{File.basename(path)} should not define its own mailbox guard"
    end
  end
end
