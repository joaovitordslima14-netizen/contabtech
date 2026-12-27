import { createClient } from "@supabase/supabase-js";

const url = import.meta.env.VITE_SUPABASE_URL;
const key = import.meta.env.VITE_SUPABASE_ANON_KEY;

export const isCloudConfigured = Boolean(url && key);

const client = isCloudConfigured ? createClient(url, key) : null;

function requireClient() {
  if (!client) throw new Error("A sincronização na nuvem não está configurada.");
  return client;
}

export async function getSession() {
  const { data, error } = await requireClient().auth.getSession();
  if (error) throw error;
  return data.session;
}

export async function signIn(email, password) {
  const { data, error } = await requireClient().auth.signInWithPassword({ email, password });
  if (error) throw new Error("E-mail ou senha incorretos.", { cause: error });
  return data.session;
}

export async function signUp(email, password) {
  const { data, error } = await requireClient().auth.signUp({ email, password });
  if (error) throw error;
  return data.session;
}

export async function signOut() {
  const { error } = await requireClient().auth.signOut();
  if (error) throw error;
}

// Envia o e-mail com link para redefinir a senha. O link volta para a própria
// página do app (mesma origem/caminho), onde a tela "Definir nova senha" abre.
export async function requestPasswordReset(email) {
  const redirectTo = `${window.location.origin}${window.location.pathname}`;
  let result;
  try {
    result = await requireClient().auth.resetPasswordForEmail(email, { redirectTo });
  } catch (error) {
    throw new Error("A nuvem não respondeu agora. Verifique sua conexão e tente novamente em alguns minutos.", { cause: error });
  }
  const { error } = result;
  if (error) {
    if (error.status === 429 || error.code === "over_email_send_rate_limit") {
      throw new Error("Muitas tentativas em pouco tempo. Aguarde alguns minutos e tente novamente.", { cause: error });
    }
    throw new Error("Não foi possível enviar o link de redefinição agora. Tente novamente em alguns minutos.", { cause: error });
  }
}

// Define a nova senha usando a sessão criada pelo link de recuperação.
export async function updatePassword(password) {
  let result;
  try {
    result = await requireClient().auth.updateUser({ password });
  } catch (error) {
    throw new Error("A nuvem não respondeu agora. Verifique sua conexão e tente novamente em alguns minutos.", { cause: error });
  }
  const { error } = result;
  if (error) {
    if (error.code === "same_password") {
      throw new Error("A nova senha precisa ser diferente da senha atual.", { cause: error });
    }
    if (error.code === "weak_password") {
      throw new Error("Senha muito fraca. Use pelo menos 8 caracteres, misturando letras e números.", { cause: error });
    }
    if (error.status === 401 || error.status === 403 || error.code === "session_not_found") {
      throw new Error("O link de redefinição expirou ou já foi usado. Peça um novo link para continuar.", { cause: error });
    }
    throw new Error("Não foi possível redefinir a senha agora. Tente novamente em alguns minutos.", { cause: error });
  }
}

// Avisa quando o app é aberto pelo link de recuperação de senha do e-mail.
export function onPasswordRecovery(callback) {
  if (!client) return () => {};
  const { data } = client.auth.onAuthStateChange((event, session) => {
    if (event === "PASSWORD_RECOVERY") callback(session);
  });
  return () => data.subscription.unsubscribe();
}

export async function loadCloudState() {
  const { data, error } = await requireClient()
    .from("user_state")
    .select("data, version")
    .maybeSingle();
  if (error) throw new Error("Não foi possível carregar os dados da nuvem.", { cause: error });
  return data ? { value: data.data, version: data.version } : null;
}

// Grava só se a versão ainda for a que este dispositivo leu, evitando sobrescrever alterações de outro aparelho.
export async function saveCloudState(userId, value, expectedVersion) {
  const supabase = requireClient();
  if (expectedVersion === null) {
    const { data, error } = await supabase
      .from("user_state")
      .insert({ user_id: userId, data: value, version: 1 })
      .select("version")
      .single();
    if (error) throw new Error("Não foi possível salvar os dados na nuvem.", { cause: error });
    return data.version;
  }
  const { data, error } = await supabase
    .from("user_state")
    .update({ data: value, version: expectedVersion + 1, updated_at: new Date().toISOString() })
    .eq("user_id", userId)
    .eq("version", expectedVersion)
    .select("version");
  if (error) throw new Error("Não foi possível salvar os dados na nuvem.", { cause: error });
  if (!data?.length) {
    throw new Error("Os dados foram alterados em outro dispositivo. Recarregue a página para ver a versão mais recente.");
  }
  return data[0].version;
}
